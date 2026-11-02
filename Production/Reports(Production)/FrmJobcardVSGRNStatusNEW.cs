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
    public partial class FrmJobcardVSGRNStatusNEW : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();
        System.Data.DataTable dt2 = new System.Data.DataTable();
        System.Data.DataTable dt3 = new System.Data.DataTable();
        System.Data.DataTable dt4 = new System.Data.DataTable();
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

        public FrmJobcardVSGRNStatusNEW()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                GrdPOFlx.Rows = 1;
                String TmpAccYr = null;
                String TmpAccYr1 = null;
                String TmpAccYr2 = null;
                int TmpFinYr = 0;
                int TmpBegYr = 0;
                String Tmpfile = null;
                int Yr = 0;
                int IncNo = 0;
                TmpAccYr = SW.SWGenAccYear();
                TmpBegYr = 2014;
                TmpAccYr2 = TmpAccYr.Substring(5, 4);
                TmpAccYr1 = TmpAccYr.Substring(0, 4);
                TmpFinYr = Convert.ToInt32(TmpAccYr2.ToString());
                IncNo = 1;
                for (Yr = TmpBegYr; Yr <= TmpFinYr - 1; Yr++)
                {
                    Tmpfile = Convert.ToInt32(Yr.ToString()) - 1 + "-" + Convert.ToInt32(Yr.ToString());
                    cmbAccYear.Items.Add(Tmpfile);
                    IncNo = IncNo + 1;
                }
                cmbAccYear.Items.Add(TmpAccYr);
                cmbAccYear.SelectedIndex = IncNo - 1;

                //TxtLocCode.Focus();
                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}
                //if (TxtLocCode.Text == "")
                //{
                //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                //}
                //CmbType.SelectedIndex = 0;

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void Callsearch(String _strOpt)
        //{
        //    try
        //    {
        //        switch (_strOpt)
        //        {
        //            case "ItemCode":
        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text == "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier Code", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtPoNo.Text != "")
        //                    {
        //                        SW.SWComSearch("select DISTINCT A.ItemCode,B.ItemName,A.SupCode,B.CustomerPartNo  from ViwSupPoAmd A,Tbl_ItemHd B where A.ItemCode=B.ItemCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "' and A.SupCode='" + TxtSuppCode.Text + "'", "ItemCode", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SupCode", "Supplier sCode", "B.CustomerPartNo ", "Customer Part No", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.ItemCode,c.ItemName,c.CustomerPartNo from ViwJobcardVSGRNStatus a,ViwSupPoAmd b,Tbl_ItemHd c where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0 and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "ItemCode", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

        //                }

        //                break;

        //            case "PoNo":

        //                if (CmbType.Text == "Summary")
        //                {
        //                    if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  and  A.LocationCode='" + TxtLocCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", " ", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo  And A.LocationCode='" + TxtLocCode.Text + "'and A.SupCode='" + TxtSuppCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where  A.PoNo=C.PoNo and  A.LocationCode='" + TxtLocCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    else if (TxtLocCode.Text != "" && TxtSuppCode.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        //SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate,A.ItemCode,B.ItemName from ViwSupPoAmd A,Tbl_ItemHd B,Tbl_POSupplierHd C  where A.ItemCode=b.ItemCode and A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
        //                        SW.SWComSearch("Select DISTINCT A.PoNo,C.PoDate from ViwSupPoAmd A,Tbl_POSupplierHd C  where   A.PoNo=C.PoNo  and A.LocationCode='" + TxtLocCode.Text + "' and A.SupCode='" + TxtSuppCode.Text + "' and A.ItemCode='" + TxtItemCode.Text + "' and a.PoNo in (select distinct PoNo from ViwPoGrnPnd)", "PoNo", "A.PoNo", "C.PoDate", this, "where", "Purchase Order No", "Purchase Order Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.PoNo,b.PoDate from ViwJobcardVSGRNStatus a,ViwSupPoAmd b where a.PoNo=b.PoNo and a.ItemCode=b.ItemCode and a.PendingQty>0";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " +"and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtSuppCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.SupCode=" + "'" + TxtSuppCode.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "PoNo", " a.PoNo", "b.PoDate", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }

        //                break;

        //            case "SupplierCode":
        //                if (CmbType.Text == "Summary")
        //                {

        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text == "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "' and A.PoNo='" + TxtPoNo.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text == "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "Desc", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                    if (TxtLocCode.Text != "" && TxtPoNo.Text != "" && TxtItemCode.Text != "")
        //                    {
        //                        SW.SWComSearch("Select DISTINCT A.SupCode,B.PartyName,A.PoNo from ViwSupPoAmd A,Tbl_VendorHd B where A.SupCode=B.PartyCode and A.LocationCode='" + TxtLocCode.Text + "'and A.PoNo='" + TxtPoNo.Text + "' and A.ItemCode='" + TxtItemCode.Text + "'", "SupplierCode", "A.SupCode", "B.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "A.PoNo", "Purchase Order No", "", "", "", "", "", "", "", "", "", 0, "");
        //                    }
        //                }
        //                else
        //                {
        //                    string str = "Select distinct a.SupCode,b.PartyName from ViwJobcardVSGRNStatus a,Tbl_VendorHd b where a.SupCode=b.PartyCode and a.PendingQty>0 ";

        //                    if (TxtLocCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocCode.Text + "'";
        //                    }
        //                    if (TxtPoNo.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.PoNo=" + "'" + TxtPoNo.Text + "'";
        //                    }

        //                    if (TxtItemCode.Text != "")
        //                    {
        //                        str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
        //                    }

        //                    SW.SWComSearch(str, "SupplierCode", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");

        //                }
        //                break;

        //            case "Location":
        //                SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        //                break;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        // 456+987/*-+9756+

    
   // }
        //}

        public void Callsearch(String _strOpt)
        {
            try
            {
                
                    switch (_strOpt)
                    {
                        case "Location":
                            SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "JobcardNo", "Location", TxtItemCode.Text, TxtSuppName.Text, txtPartCode.Text, CmbVendorType.Text, cmbAccYear.Text , "", "", "", "");
                            break;
                        case "Invoice":
                            //if (CmbType.Text == "Invoice WIse")
                            //{
                            if (CmbType.Text == "Jobcard No Wise")
                            {
                                if (TxtJobCard.Text != "")
                                {
                                    SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "INVOICE", "Invoice", "", TxtSuppName.Text, txtPartCode.Text, TxtJobCard.Text, CmbVendorType.Text, cmbAccYear.Text, "", "", "");
                                }
                                else
                                {
                                    MessageBox.Show("Select Jobcard No First");
                                }
                            }
                            else
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "INVOICE", "Invoice", SWOT_MFG.MdlAuto.StrAccYear, TxtSuppName.Text, "", "", "", cmbAccYear.Text, TxtJobCard.Text, "", "");
                            }
                                 //}
                            
                            break;
                        case "ItemCode":
                            if (CmbType.Text == "Jobcard No Wise")
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "ItemCodeNew", "ItemCode", txtInvoiceNo.Text, TxtSuppName.Text, txtPartCode.Text, CmbVendorType.Text, cmbAccYear.Text, CmbType.Text, TxtJobCard.Text, "", "");
                            }
                            else
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "ItemCode", "ItemCode", txtInvoiceNo.Text, TxtSuppName.Text, txtPartCode.Text, CmbVendorType.Text, cmbAccYear.Text, CmbType.Text, TxtJobCard.Text, "", "");
                            }
                            break;
                        case "SupplierCode":
                            if (CmbType.Text == "Invoice WIse")
                            {
                                //SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "SupplierCode", "SupplierCode", txtInvoiceNo.Text, TxtItemCode.Text, txtPartCode.Text, "", "", "", "", "", "");
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "GRNNOINVOICE", "SupplierCode", "", txtInvoiceNo.Text, txtPartCode.Text, TxtJobCard.Text, CmbVendorType.Text, cmbAccYear.Text, "", "", CmbType.Text);
                            }
                            else if (CmbType.Text == "Batch No Wise")
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "BatchNO", "SupplierCode", CmbVendorType.Text, cmbAccYear.Text, "", "", "", "", "", "", CmbType.Text);
                            }
                            else
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "GRNNOINV", "SupplierCode", SWOT_MFG.MdlAuto.StrAccYear, txtInvoiceNo.Text, txtPartCode.Text, TxtJobCard.Text, CmbVendorType.Text, cmbAccYear.Text, "", "", CmbType.Text);
                                //SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "SupplierCode1", "SupplierCode", CmbVendorType.Text, cmbAccYear.Text, "", "", "", "", "", "", "");
                            }
                            break;
                        case "Jobcardno":
                            if (CmbType.Text == "Invoice WIse")
                            {
                                //SW.SWComSearch("JobcardVSGRNStatusCALLSEARCH", "SupplierCode", "SupplierCode", txtInvoiceNo.Text, TxtItemCode.Text, txtPartCode.Text, "", "", "", "", "", "");
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "JOBCARDINVOICE", "Jobcardno", "", TxtSuppName.Text, txtInvoiceNo.Text, txtPartCode.Text, CmbVendorType.Text, cmbAccYear.Text, TxtJobCard.Text, "", "");
                            }
                            else if (CmbType.Text == "Jobcard No Wise")
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "JOBCARDINVOICEjobcard", "Jobcardno", TxtItemCode.Text, TxtSuppName.Text, txtInvoiceNo.Text, txtPartCode.Text, CmbVendorType.Text, cmbAccYear.Text, TxtJobCard.Text, "", "");
                            }
                            else
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "Jobcardno", "Jobcardno", TxtItemCode.Text, TxtSuppName.Text, CmbVendorType.Text, cmbAccYear.Text, TxtJobCard.Text, "", "", "", "");
                            }

                            break;
                        case "PoNo":
                            if (CmbType.Text == "Invoice WIse")
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "ITEMCODEINVOICE", "PoNo", "", TxtSuppName.Text, txtInvoiceNo.Text, TxtJobCard.Text, CmbVendorType.Text, cmbAccYear.Text, "", "", "");
                            }
                            else if (CmbType.Text == "Jobcard No Wise")
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "PoNonew", "PoNo", TxtItemCode.Text, CmbVendorType.Text, cmbAccYear.Text, TxtJobCard.Text, TxtSuppName.Text, txtInvoiceNo.Text, "", "", "");

                            }
                            else
                            {
                                SW.SWComSearch("JobcardVSGRNStatusCALLSEARCHNEW", "PoNo", "PoNo", TxtItemCode.Text, CmbVendorType.Text, cmbAccYear.Text, TxtSuppName.Text, TxtJobCard.Text, "", "", "", "");
                            }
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


        

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ItemCode":
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        TxtItemCode.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        break;

                    case "Invoice":
                    
                        txtInvoiceNo.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        break;

                    case "PoNo":
                        txtPartCode.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                        break;
                     case "Jobcardno":
                        TxtJobCard.Text = FrmViewNew.listvar;
                        break;
                    case "SupplierCode":
                        TxtSuppName.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar4;
                        TxtItemCode.Text = FrmViewNew.ListSubVar3;
                        dt.Rows.Clear();
                        //  TxtSuppCode.Text = FrmViewNew.listvar;
                        break;

                    case "Location":
                        txtInvoiceNo.Text = FrmViewNew.listvar;
                        dt.Rows.Clear();
                      //  TxtLocName.Text = FrmViewNew.ListSubVar;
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

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Vendor Type");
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {



                // Cursor.Current = Cursors.WaitCursor;
                // C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                // cc2.BackColor = Color.LightCyan;

                // C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                // cc3.BackColor = Color.LightSkyBlue;

                // C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor8");
                // cc3.ForeColor = Color.DeepPink;

                // C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                // cc4.BackColor = Color.Silver;

                // C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor7");
                // cc5.BackColor = Color.Pink;

                // GrdSummary.DataSource = null;
                // GrdSummary.Rows.Count = 2;
                // GrdSummary.Rows.Fixed = 2;
                // GrdSummary.Cols.Count = 84;
                // GrdSummary[0, 0] = "SL.No";
                // GrdSummary[1, 0] = "SL NO";
                // GrdSummary[0, 1] = "Material Inward";
                // GrdSummary[1, 1] = "GrnNo";
                // GrdSummary[0, 2] = "Material Inward";
                // GrdSummary[1, 2] = "GrnDate";
                // GrdSummary[0, 3] = "Material Inward";
                // GrdSummary[1, 3] = "ItemCode";
                // GrdSummary[0, 4] = "Material Inward";
                // GrdSummary[1, 4] = "ItemName";
                // GrdSummary[0, 5] = "Material Inward";
                // GrdSummary[1, 5] = "Quantity";
                // GrdSummary[0, 6] = "Material Inward";
                // GrdSummary[1, 6] = "Uom";
                // GrdSummary[0, 7] = "Material Inward";
                // GrdSummary[1, 7] = "LotNo";

                // GrdSummary[0, 8] = "RM Conversion Issue1";
                // GrdSummary[1, 8] = "Issue No";
                // GrdSummary[0, 9] = "RM Conversion Issue1";
                // GrdSummary[1, 9] = "Issue Date";
                // GrdSummary[0, 10] = "RM Conversion Issue1";
                // GrdSummary[1, 10] = "ItemCode";
                // GrdSummary[0, 11] = "RM Conversion Issue1";
                // GrdSummary[1, 11] = "ItemName";
                // GrdSummary[0, 12] = "RM Conversion Issue1";
                // GrdSummary[1, 12] = "Quantity";
                // GrdSummary[0, 13] = "RM Conversion Issue1";
                // GrdSummary[1, 13] = "Uom";

                // GrdSummary[0, 14] = "RM Conversion Entry1";
                // GrdSummary[1, 14] = "Entry No";
                // GrdSummary[0, 15] = "RM Conversion Entry1";
                // GrdSummary[1, 15] = "Entry Date";
                // GrdSummary[0, 16] = "RM Conversion Entry1";
                // GrdSummary[1, 16] = "ItemCode";
                // GrdSummary[0, 17] = "RM Conversion Entry1";
                // GrdSummary[1, 17] = "ItemName";
                // GrdSummary[0, 18] = "RM Conversion Entry1";
                // GrdSummary[1, 18] = "Quantity";
                // GrdSummary[0, 19] = "RM Conversion Entry1";
                // GrdSummary[1, 19] = "Uom";


                // GrdSummary[0, 20] = "RM Conversion Issue2";
                // GrdSummary[1, 20] = "Issue No";
                // GrdSummary[0, 21] = "RM Conversion Issue2";
                // GrdSummary[1, 21] = "Issue Date";
                // GrdSummary[0, 22] = "RM Conversion Issue2";
                // GrdSummary[1, 22] = "ItemCode";
                // GrdSummary[0, 23] = "RM Conversion Issue2";
                // GrdSummary[1, 23] = "ItemName";
                // GrdSummary[0, 24] = "RM Conversion Issue2";
                // GrdSummary[1, 24] = "Quantity";
                // GrdSummary[0, 25] = "RM Conversion Issue2";
                // GrdSummary[1, 25] = "Uom";

                // GrdSummary[0, 26] = "RM Conversion Entry2";
                // GrdSummary[1, 26] = "Entry No";
                // GrdSummary[0, 27] = "RM Conversion Entry2";
                // GrdSummary[1, 27] = "Entry Date";
                // GrdSummary[0, 28] = "RM Conversion Entry2";
                // GrdSummary[1, 28] = "ItemCode";
                // GrdSummary[0, 29] = "RM Conversion Entry2";
                // GrdSummary[1, 29] = "ItemName";
                // GrdSummary[0, 30] = "RM Conversion Entry2";
                // GrdSummary[1, 30] = "Quantity";
                // GrdSummary[0, 31] = "RM Conversion Entry2";
                // GrdSummary[1, 31] = "Uom";

                // GrdSummary[0, 32] = "Material Issue";
                // GrdSummary[1, 32] = "IssueNo";
                // GrdSummary[0, 33] = "Material Issue";
                // GrdSummary[1, 33] = "IssueDate";
                // GrdSummary[0, 34] = "Material Issue";
                // GrdSummary[1, 34] = "ItemCode";
                // GrdSummary[0, 35] = "Material Issue";
                // GrdSummary[1, 35] = "ItemName";
                // GrdSummary[0, 36] = "Material Issue";
                // GrdSummary[1, 36] = "Quantity";
                // GrdSummary[0, 37] = "Material Issue";
                // GrdSummary[1, 37] = "Uom";
                // GrdSummary[0, 38] = "Material Issue";
                // GrdSummary[1, 38] = "Part NO";
                // GrdSummary[0, 39] = "Material Issue";
                // GrdSummary[1, 39] = "Jobcard No";                   
                // GrdSummary[0, 40] = "Material Issue";
                // GrdSummary[1, 40] = "RM Lot No";


                // GrdSummary[0, 41] = "Production Entry Inhouse";
                // GrdSummary[1, 41] = "Production Entry No";
                // GrdSummary[0, 42] = "Production Entry Inhouse";
                // GrdSummary[1, 42] = "Date";
                // GrdSummary[0, 43] = "Production Entry Inhouse";
                // GrdSummary[1, 43] = "Inspection No";
                // GrdSummary[0, 44] = "Production Entry Inhouse";
                // GrdSummary[1, 44] = "Inspection Date";
                // GrdSummary[0, 45] = "Production Entry Inhouse";
                // GrdSummary[1, 45] = "Jobcard No";
                // GrdSummary[0, 46] = "Production Entry Inhouse";
                // GrdSummary[1, 46] = "Ret.Item Code";
                // GrdSummary[0, 47] = "Production Entry Inhouse";
                // GrdSummary[1, 47] = "Ret.Item Name";
                // GrdSummary[0, 48] = "Production Entry Inhouse";
                // GrdSummary[1, 48] = "Qty";
                // GrdSummary[0, 49] = "Production Entry Inhouse";
                // GrdSummary[1, 49] = "Uom";
                // GrdSummary[0, 50] = "Production Entry Inhouse";
                // GrdSummary[1, 50] = "OpNo";
                // GrdSummary[0, 51] = "Production Entry Inhouse";
                // GrdSummary[1, 51] = "Operator Name";


                // GrdSummary[0, 52] = "Subcontractor DC";
                // GrdSummary[1, 52] = "Dc No";
                // GrdSummary[0, 53] = "Subcontractor DC";
                // GrdSummary[1, 53] = "Dc Date";
                // GrdSummary[0, 54] = "Subcontractor DC";
                // GrdSummary[1, 54] = "Jobcard No";
                // GrdSummary[0, 55] = "Subcontractor DC";
                // GrdSummary[1, 55] = "Qty";
                // GrdSummary[0, 56] = "Subcontractor DC";
                // GrdSummary[1, 56] = "Uom";
                // GrdSummary[0, 57] = "Subcontractor DC";
                // GrdSummary[1, 57] = "RetItemCode";
                // GrdSummary[0, 58] = "Subcontractor DC";
                // GrdSummary[1, 58] = "RetItemName";
                // GrdSummary[0, 59] = "Subcontractor DC";
                // GrdSummary[1, 59] = "OpNo";




                // GrdSummary[0, 60] = "Subcontractor Inspection";
                // GrdSummary[1, 60] = "Inspection No";
                // GrdSummary[0, 61] = "Subcontractor Inspection";
                // GrdSummary[1, 61] = "Date";
                // GrdSummary[0, 62] = "Subcontractor Inspection";
                // GrdSummary[1, 62] = "GRN No";
                // GrdSummary[0, 63] = "Subcontractor Inspection";
                // GrdSummary[1, 63] = "GRN Dt";
                // GrdSummary[0, 64] = "Subcontractor Inspection";
                // GrdSummary[1, 64] = "JobCard No";
                // GrdSummary[0, 65] = "Subcontractor Inspection";
                // GrdSummary[1, 65] = "SC Code";
                // GrdSummary[0, 66] = "Subcontractor Inspection";
                // GrdSummary[1, 66] = "Prod Code";
                // GrdSummary[0, 67] = "Subcontractor Inspection";
                // GrdSummary[1, 67] = "Accpt Qty";

                // //GrdSummary.Cols[58].Visible = false;
                // //GrdSummary.Cols[59].Visible = false;
                // //GrdSummary.Cols[60].Visible = false;
                // //GrdSummary.Cols[61].Visible = false;
                // //GrdSummary.Cols[62].Visible = false;
                // //GrdSummary.Cols[63].Visible = false;
                // //GrdSummary.Cols[64].Visible = false;

                // //GrdSummary[0, 49] = "Subcontractor GRN";
                // //GrdSummary[1, 49] = "GRN No";
                // //GrdSummary[0, 50] = "Subcontractor GRN";
                // //GrdSummary[1, 50] = "GRN Date";
                // //GrdSummary[0, 51] = "Subcontractor GRN";
                // //GrdSummary[1, 51] = "Jobcard No";
                // //GrdSummary[0, 52] = "Subcontractor GRN";
                // //GrdSummary[1, 52] = "Qty";
                // //GrdSummary[0, 53] = "Subcontractor GRN";
                // //GrdSummary[1, 53] = "RetItemCode";
                // //GrdSummary[0, 54] = "Subcontractor GRN";
                // //GrdSummary[1, 54] = "RetItemName";
                // //GrdSummary[0, 55] = "Subcontractor GRN";
                // //GrdSummary[1, 55] = "OpNo";

                // GrdSummary[0, 68] = "Final Inspection";
                // GrdSummary[1, 68] = "Inspection No";
                // GrdSummary[0, 69] = "Final Inspection";
                // GrdSummary[1, 69] = "Date";
                // GrdSummary[0, 70] = "Final Inspection";
                // GrdSummary[1, 70] = "Jobcard No";
                // GrdSummary[0, 71] = "Final Inspection";
                // GrdSummary[1, 71] = "Part Code";
                // GrdSummary[0, 72] = "Final Inspection";
                // GrdSummary[1, 72] = "Qty";
                // GrdSummary[0, 73] = "Final Inspection";
                // GrdSummary[1, 73] = "Uom";


                // GrdSummary[0, 74] = "Invoice Details";
                // GrdSummary[1, 74] = "Invoice No";
                // GrdSummary[0, 75] = "Invoice Details";
                // GrdSummary[1, 75] = "Invoice Date";
                // GrdSummary[0, 76] = "Invoice Details";
                // GrdSummary[1, 76] = "Jobcard No";
                // GrdSummary[0, 77] = "Invoice Details";
                // GrdSummary[1, 77] = "Part Code";
                // GrdSummary[0, 78] = "Invoice Details";
                // GrdSummary[1, 78] = "Customer PartNo";
                // GrdSummary[0, 79] = "Invoice Details";
                // GrdSummary[1, 79] = "Qty";
                // GrdSummary[0, 80] = "Invoice Details";
                // GrdSummary[1, 80] = "Uom";
                // GrdSummary[0, 81] = "Invoice Details";
                // GrdSummary[1, 81] = "InvoiceQty";
                // GrdSummary[0, 82] = "Invoice Details";
                // GrdSummary[1, 82] = "InvoiceUom";
                // GrdSummary[0, 83] = "Invoice Details";
                // GrdSummary[1, 83] = "PDI No";


                // GrdSummary.Rows.Add();

                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "Material Inward", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {
                //         Cursor.Current = Cursors.WaitCursor;
                //         GrdSummary[i + 2, 1] = dt.Rows[i]["GrnNo"];
                //         GrdSummary[i + 2, 2] = dt.Rows[i]["GrnDate"];
                //         GrdSummary[i + 2, 3] = dt.Rows[i]["ItemCode"];
                //         GrdSummary[i + 2, 4] = dt.Rows[i]["ItemName"];
                //         GrdSummary[i + 2, 5] = dt.Rows[i]["Quantity"];
                //         GrdSummary[i + 2, 6] = dt.Rows[i]["UOM"];
                //         GrdSummary[i + 2, 7] = dt.Rows[i]["BatchNo"];
                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();
                //         //if (Convert.ToDouble(GrdSummary[i + 2, 8]) == 0)
                //         //{
                //         //    this.GrdSummary.Rows[i+2].Style = this.GrdSummary.Styles["ColumnColor"];
                //         //}

                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "RMConversion Material Issue1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {

                //         Cursor.Current = Cursors.WaitCursor;
                //         GrdSummary[i + 2, 8] = dt.Rows[i]["IssueNo"];
                //         GrdSummary[i + 2, 9] = dt.Rows[i]["IssueDate"];
                //         GrdSummary[i + 2, 10] = dt.Rows[i]["ItemCode"];
                //         GrdSummary[i + 2, 11] = dt.Rows[i]["ItemName"];
                //         GrdSummary[i + 2, 12] = dt.Rows[i]["Quantity"];
                //         GrdSummary[i + 2, 13] = dt.Rows[i]["UOM"];
                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "RM Conversion Entry1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {

                //         Cursor.Current = Cursors.WaitCursor;
                //         GrdSummary[i + 2, 14] = dt.Rows[i]["EntryNo"];
                //         GrdSummary[i + 2, 15] = dt.Rows[i]["EntryDate"];
                //         GrdSummary[i + 2, 16] = dt.Rows[i]["MaterialCode"];
                //         GrdSummary[i + 2, 17] = dt.Rows[i]["ItemName"];
                //         GrdSummary[i + 2, 18] = dt.Rows[i]["Qty"];
                //         GrdSummary[i + 2, 19] = dt.Rows[i]["UOM"];
                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "RMConversion Material Issue2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {

                //         Cursor.Current = Cursors.WaitCursor;
                //         GrdSummary[i + 2, 20] = dt.Rows[i]["IssueNo"];
                //         GrdSummary[i + 2, 21] = dt.Rows[i]["IssueDate"];
                //         GrdSummary[i + 2, 22] = dt.Rows[i]["ItemCode"];
                //         GrdSummary[i + 2, 23] = dt.Rows[i]["ItemName"];
                //         GrdSummary[i + 2, 24] = dt.Rows[i]["Quantity"];
                //         GrdSummary[i + 2, 25] = dt.Rows[i]["UOM"];
                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "RM Conversion Entry2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {


                //         GrdSummary[i + 2, 26] = dt.Rows[i]["EntryNo"];
                //         GrdSummary[i + 2, 27] = dt.Rows[i]["EntryDate"];
                //         GrdSummary[i + 2, 28] = dt.Rows[i]["MaterialCode"];
                //         GrdSummary[i + 2, 29] = dt.Rows[i]["ItemName"];
                //         GrdSummary[i + 2, 30] = dt.Rows[i]["Qty"];
                //         GrdSummary[i + 2, 31] = dt.Rows[i]["UOM"];
                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "Material Issue", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {

                //         if (dt.Rows[i]["IssueNo"] != "")
                //         {
                //             GrdSummary[i + 2, 32] = dt.Rows[i]["IssueNo"];
                //             GrdSummary[i + 2, 33] = dt.Rows[i]["IssueDate"];
                //             GrdSummary[i + 2, 34] = dt.Rows[i]["ItemCode"];
                //             GrdSummary[i + 2, 35] = dt.Rows[i]["ItemName"];
                //             GrdSummary[i + 2, 36] = dt.Rows[i]["Quantity"];
                //             GrdSummary[i + 2, 37] = dt.Rows[i]["UOM"];
                //             GrdSummary[i + 2, 38] = dt.Rows[i]["PartCode"];
                //             GrdSummary[i + 2, 39] = dt.Rows[i]["JobCardNo"];
                //             GrdSummary[i + 2, 40] = dt.Rows[i]["lotno"];
                //         }


                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "InprocessInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                //if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {


                //         //GrdSummary[i + 2, 41] = dt.Rows[i]["ProdNo"];
                //         //GrdSummary[i + 2, 42] = dt.Rows[i]["ProdDate"];
                //         GrdSummary[i + 2, 41] = dt.Rows[i]["ProductionNo"];
                //         GrdSummary[i + 2, 42] = dt.Rows[i]["ProductionDate"];
                //         GrdSummary[i + 2, 43] = dt.Rows[i]["InspectionNo"];
                //         GrdSummary[i + 2, 44] = dt.Rows[i]["InspectDate"];
                //         GrdSummary[i + 2, 45] = dt.Rows[i]["JobCardNo"];
                //         GrdSummary[i + 2, 46] = dt.Rows[i]["OperationCode"];
                //         GrdSummary[i + 2, 47] = dt.Rows[i]["RetItemName"];
                //         GrdSummary[i + 2, 48] = dt.Rows[i]["QTY"];
                //         GrdSummary[i + 2, 49] = dt.Rows[i]["UOM"];
                //         GrdSummary[i + 2, 50] = dt.Rows[i]["OpNo"];
                //         GrdSummary[i + 2, 51] = dt.Rows[i]["OperatorName"];

                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }

                // dt3 = BL.SelectGRNTracability(TxtItemCode.Text, "SubcontractorDC", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt3.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt3.Rows.Count; i++)
                //     {


                //         GrdSummary[i + 2, 52] = dt3.Rows[i]["DesMemoNo"];
                //         GrdSummary[i + 2, 53] = dt3.Rows[i]["DesMemoDate"];
                //         GrdSummary[i + 2, 54] = dt3.Rows[i]["JobCardNo"];
                //         GrdSummary[i + 2, 55] = dt3.Rows[i]["QTY"];
                //         GrdSummary[i + 2, 56] = dt3.Rows[i]["UOM"];
                //         GrdSummary[i + 2, 57] = dt3.Rows[i]["RetItemCode"];
                //         GrdSummary[i + 2, 58] = dt3.Rows[i]["RetItemName"];
                //         GrdSummary[i + 2, 59] = dt3.Rows[i]["OpNo"];


                //         if (dt3.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }

                // }




                // dt2 = BL.SelectGRNTracability(TxtItemCode.Text, "SCInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt2.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt2.Rows.Count; i++)
                //     {


                //         GrdSummary[i + 2, 60] = dt2.Rows[i]["InspNo"];
                //         GrdSummary[i + 2, 61] = dt2.Rows[i]["InspDt"];
                //         GrdSummary[i + 2, 62] = dt2.Rows[i]["GRNNo"];
                //         GrdSummary[i + 2, 63] = dt2.Rows[i]["GRNDt"];
                //         GrdSummary[i + 2, 64] = dt2.Rows[i]["JobCardNo"];
                //         GrdSummary[i + 2, 65] = dt2.Rows[i]["SCCode"];
                //         GrdSummary[i + 2, 66] = dt2.Rows[i]["ProdCode"];
                //         GrdSummary[i + 2, 67] = dt2.Rows[i]["AccptQty"];


                //         if (dt2.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "FinalInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {


                //         GrdSummary[i + 2, 68] = dt.Rows[i]["InspNo"];
                //         GrdSummary[i + 2, 69] = dt.Rows[i]["InspDt"];
                //         GrdSummary[i + 2, 70] = dt.Rows[i]["JobCardNo"];
                //         GrdSummary[i + 2, 71] = dt.Rows[i]["PartCode"];
                //         GrdSummary[i + 2, 72] = dt.Rows[i]["QTY"];
                //         GrdSummary[i + 2, 73] = dt.Rows[i]["UOM"];



                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // dt = BL.SelectGRNTracability(TxtItemCode.Text, "Invoice", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                // if (dt.Rows.Count > 0)
                // {
                //     for (int i = 0; i < dt.Rows.Count; i++)
                //     {


                //         GrdSummary[i + 2, 74] = dt.Rows[i]["invoiceno"];
                //         GrdSummary[i + 2, 75] = dt.Rows[i]["InvoiceDate"];
                //         GrdSummary[i + 2, 76] = dt.Rows[i]["JobCardNo"];
                //         GrdSummary[i + 2, 77] = dt.Rows[i]["PartCode"];
                //         GrdSummary[i + 2, 78] = dt.Rows[i]["CustomerPartNo"];
                //         GrdSummary[i + 2, 79] = dt.Rows[i]["QTY"];
                //         GrdSummary[i + 2, 80] = dt.Rows[i]["UOM"];
                //         GrdSummary[i + 2, 81] = dt.Rows[i]["Invoiceqty"];
                //         GrdSummary[i + 2, 82] = dt.Rows[i]["InvoiceUom"];
                //         GrdSummary[i + 2, 83] = dt.Rows[i]["PreDespatchNo"];

                //         if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                //             GrdSummary.Rows.Add();


                //     }
                // }
                // this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor4"];

                // this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor5"];

                // this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor6"];
                // this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor6"];
                // this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor6"];
                // this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor6"];
                // this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor6"];
                // this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor6"];

                // this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[21].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[22].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[23].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[24].Style = this.GrdSummary.Styles["ColumnColor7"];

                // this.GrdSummary.Cols[25].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[26].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[27].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[28].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[29].Style = this.GrdSummary.Styles["ColumnColor4"];

                // this.GrdSummary.Cols[30].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[31].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[32].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[33].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[34].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[35].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[36].Style = this.GrdSummary.Styles["ColumnColor5"];

                // this.GrdSummary.Cols[37].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[38].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[39].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[40].Style = this.GrdSummary.Styles["ColumnColor5"];
                // this.GrdSummary.Cols[41].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[42].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[43].Style = this.GrdSummary.Styles["ColumnColor4"];

                // this.GrdSummary.Cols[44].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[45].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[46].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[47].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[48].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[49].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[50].Style = this.GrdSummary.Styles["ColumnColor4"];


                // this.GrdSummary.Cols[51].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[52].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[53].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[54].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[55].Style = this.GrdSummary.Styles["ColumnColor7"];

                // this.GrdSummary.Cols[56].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[57].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[58].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[59].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[60].Style = this.GrdSummary.Styles["ColumnColor7"];

                // this.GrdSummary.Cols[61].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[62].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[63].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[64].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[65].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[66].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[67].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[68].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[69].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[70].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[71].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[72].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[73].Style = this.GrdSummary.Styles["ColumnColor7"];
                // //this.GrdSummary.Cols[81].Style = this.GrdSummary.Styles["ColumnColor7"];
                // this.GrdSummary.Cols[74].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[75].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[76].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[77].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[78].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[79].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[80].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[81].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[82].Style = this.GrdSummary.Styles["ColumnColor4"];
                // this.GrdSummary.Cols[83].Style = this.GrdSummary.Styles["ColumnColor4"];

                // GrdSummary.AllowMerging = AllowMergingEnum.Free;

                // GrdSummary.Rows[0].AllowMerging = true;
                // GrdSummary.Rows[1].AllowMerging = true;
                // GrdSummary.Rows[2].AllowMerging = true;
                // GrdSummary.Cols[0].AllowMerging = true;
                // GrdSummary.Cols[1].AllowMerging = true;
                // GrdSummary.Cols[2].AllowMerging = true;
                // GrdSummary.Cols[3].AllowMerging = true;
                // GrdSummary.Cols[4].AllowMerging = true;
                // GrdSummary.Cols[5].AllowMerging = true;
                // GrdSummary.Cols[6].AllowMerging = true;
                // GrdSummary.Cols[7].AllowMerging = true;
                // GrdSummary.Cols[8].AllowMerging = true;
                // GrdSummary.Cols[9].AllowMerging = true;
                // GrdSummary.Cols[10].AllowMerging = true;
                // GrdSummary.Cols[13].AllowMerging = true;
                // GrdSummary.Cols[14].AllowMerging = true;
                // GrdSummary.Cols[11].AllowMerging = true;
                // GrdSummary.Cols[12].AllowMerging = true;
                // GrdSummary.Cols[13].AllowMerging = true;
                // GrdSummary.Cols[14].AllowMerging = true;
                // GrdSummary.Cols[15].AllowMerging = true;
                // GrdSummary.Cols[16].AllowMerging = true;
                // GrdSummary.Cols[17].AllowMerging = true;
                // GrdSummary.Cols[18].AllowMerging = true;
                // GrdSummary.Cols[19].AllowMerging = true;
                // GrdSummary.Cols[20].AllowMerging = true;
                // GrdSummary.Cols[21].AllowMerging = true;

                // GrdSummary.Cols[22].AllowMerging = true;
                // GrdSummary.Cols[23].AllowMerging = true;
                // GrdSummary.Cols[24].AllowMerging = true;
                // GrdSummary.Cols[25].AllowMerging = true;
                // GrdSummary.Cols[26].AllowMerging = true;
                // GrdSummary.Cols[27].AllowMerging = true;
                // GrdSummary.Cols[28].AllowMerging = true;
                // GrdSummary.Cols[29].AllowMerging = true;
                // GrdSummary.Cols[30].AllowMerging = true;

                // GrdSummary.Cols[31].AllowMerging = true;
                // GrdSummary.Cols[32].AllowMerging = true;
                // GrdSummary.Cols[33].AllowMerging = true;
                // GrdSummary.Cols[34].AllowMerging = true;
                // GrdSummary.Cols[35].AllowMerging = true;
                // GrdSummary.Cols[36].AllowMerging = true;
                // GrdSummary.Cols[37].AllowMerging = true;
                // GrdSummary.Cols[38].AllowMerging = true;
                // GrdSummary.Cols[39].AllowMerging = true;

                // GrdSummary.Cols[40].AllowMerging = true;
                // GrdSummary.Cols[41].AllowMerging = true;
                // GrdSummary.Cols[42].AllowMerging = true;
                // GrdSummary.Cols[43].AllowMerging = true;
                // GrdSummary.Cols[44].AllowMerging = true;
                // GrdSummary.Cols[45].AllowMerging = true;
                // GrdSummary.Cols[46].AllowMerging = true;
                // GrdSummary.Cols[47].AllowMerging = true;
                // GrdSummary.Cols[48].AllowMerging = true;

                // GrdSummary.Cols[49].AllowMerging = true;

                // GrdSummary.Cols[50].AllowMerging = true;
                // GrdSummary.Cols[51].AllowMerging = true;
                // GrdSummary.Cols[52].AllowMerging = true;
                // GrdSummary.Cols[53].AllowMerging = true;
                // GrdSummary.Cols[54].AllowMerging = true;
                // GrdSummary.Cols[55].AllowMerging = true;

                // GrdSummary.Cols[56].AllowMerging = true;
                // GrdSummary.Cols[57].AllowMerging = true;
                // GrdSummary.Cols[58].AllowMerging = true;
                // GrdSummary.Cols[59].AllowMerging = true;
                // GrdSummary.Cols[60].AllowMerging = true;
                // GrdSummary.Cols[61].AllowMerging = true;
                // GrdSummary.Cols[62].AllowMerging = true;
                // GrdSummary.Cols[63].AllowMerging = true;


                // GrdSummary.Cols[64].AllowMerging = true;
                // GrdSummary.Cols[65].AllowMerging = true;
                // GrdSummary.Cols[66].AllowMerging = true;
                // GrdSummary.Cols[67].AllowMerging = true;
                // GrdSummary.Cols[68].AllowMerging = true;
                // GrdSummary.Cols[69].AllowMerging = true;
                // GrdSummary.Cols[70].AllowMerging = true;
                // GrdSummary.Cols[71].AllowMerging = true;

                // GrdSummary.Cols[72].AllowMerging = true;
                // GrdSummary.Cols[73].AllowMerging = true;
                // GrdSummary.Cols[74].AllowMerging = true;
                // GrdSummary.Cols[75].AllowMerging = true;
                // GrdSummary.Cols[76].AllowMerging = true;
                // GrdSummary.Cols[77].AllowMerging = true;
                // GrdSummary.Cols[78].AllowMerging = true;
                // GrdSummary.Cols[79].AllowMerging = true;
                // GrdSummary.Cols[80].AllowMerging = true;
                // GrdSummary.Cols[81].AllowMerging = true;
                // GrdSummary.Cols[82].AllowMerging = true;

                // GrdSummary.AllowMerging = AllowMergingEnum.RestrictCols;
                // GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                // GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                // GrdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                // C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                // cc1.BackColor = Color.Red;
                // cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                // //GrdSummary.Rows[0].Style = cc7;
                // //GrdSummary.Rows[1].Style = cc7;
                // SW.SWRowHeaderNoComp(GrdSummary);
                // GrdSummary.AutoSizeCols();
                // Cursor.Current = Cursors.Default;


                if (CmbType.Text == "Invoice WIse")
                {
                    Cursor.Current = Cursors.WaitCursor;
                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc2.BackColor = Color.LightCyan;

                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightSkyBlue;

                    C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor8");
                    cc3.ForeColor = Color.DeepPink;

                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                    cc4.BackColor = Color.Silver;

                    C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor7");
                    cc5.BackColor = Color.Pink;

                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 2;
                    GrdSummary.Rows.Fixed = 2;
                    GrdSummary.Cols.Count = 84;
                    GrdSummary[0, 0] = "SL.No";
                    GrdSummary[1, 0] = "SL NO";
                    GrdSummary[0, 1] = "Material Inward";
                    GrdSummary[1, 1] = "GrnNo";
                    GrdSummary[0, 2] = "Material Inward";
                    GrdSummary[1, 2] = "GrnDate";
                    GrdSummary[0, 3] = "Material Inward";
                    GrdSummary[1, 3] = "ItemCode";
                    GrdSummary[0, 4] = "Material Inward";
                    GrdSummary[1, 4] = "ItemName";
                    GrdSummary[0, 5] = "Material Inward";
                    GrdSummary[1, 5] = "Quantity";
                    GrdSummary[0, 6] = "Material Inward";
                    GrdSummary[1, 6] = "Uom";
                    GrdSummary[0, 7] = "Material Inward";
                    GrdSummary[1, 7] = "LotNo";

                    GrdSummary[0, 8] = "RM Conversion Issue1";
                    GrdSummary[1, 8] = "Issue No";
                    GrdSummary[0, 9] = "RM Conversion Issue1";
                    GrdSummary[1, 9] = "Issue Date";
                    GrdSummary[0, 10] = "RM Conversion Issue1";
                    GrdSummary[1, 10] = "ItemCode";
                    GrdSummary[0, 11] = "RM Conversion Issue1";
                    GrdSummary[1, 11] = "ItemName";
                    GrdSummary[0, 12] = "RM Conversion Issue1";
                    GrdSummary[1, 12] = "Quantity";
                    GrdSummary[0, 13] = "RM Conversion Issue1";
                    GrdSummary[1, 13] = "Uom";

                    GrdSummary[0, 14] = "RM Conversion Entry1";
                    GrdSummary[1, 14] = "Entry No";
                    GrdSummary[0, 15] = "RM Conversion Entry1";
                    GrdSummary[1, 15] = "Entry Date";
                    GrdSummary[0, 16] = "RM Conversion Entry1";
                    GrdSummary[1, 16] = "ItemCode";
                    GrdSummary[0, 17] = "RM Conversion Entry1";
                    GrdSummary[1, 17] = "ItemName";
                    GrdSummary[0, 18] = "RM Conversion Entry1";
                    GrdSummary[1, 18] = "Quantity";
                    GrdSummary[0, 19] = "RM Conversion Entry1";
                    GrdSummary[1, 19] = "Uom";


                    GrdSummary[0, 20] = "RM Conversion Issue2";
                    GrdSummary[1, 20] = "Issue No";
                    GrdSummary[0, 21] = "RM Conversion Issue2";
                    GrdSummary[1, 21] = "Issue Date";
                    GrdSummary[0, 22] = "RM Conversion Issue2";
                    GrdSummary[1, 22] = "ItemCode";
                    GrdSummary[0, 23] = "RM Conversion Issue2";
                    GrdSummary[1, 23] = "ItemName";
                    GrdSummary[0, 24] = "RM Conversion Issue2";
                    GrdSummary[1, 24] = "Quantity";
                    GrdSummary[0, 25] = "RM Conversion Issue2";
                    GrdSummary[1, 25] = "Uom";

                    GrdSummary[0, 26] = "RM Conversion Entry2";
                    GrdSummary[1, 26] = "Entry No";
                    GrdSummary[0, 27] = "RM Conversion Entry2";
                    GrdSummary[1, 27] = "Entry Date";
                    GrdSummary[0, 28] = "RM Conversion Entry2";
                    GrdSummary[1, 28] = "ItemCode";
                    GrdSummary[0, 29] = "RM Conversion Entry2";
                    GrdSummary[1, 29] = "ItemName";
                    GrdSummary[0, 30] = "RM Conversion Entry2";
                    GrdSummary[1, 30] = "Quantity";
                    GrdSummary[0, 31] = "RM Conversion Entry2";
                    GrdSummary[1, 31] = "Uom";

                    GrdSummary[0, 32] = "Material Issue";
                    GrdSummary[1, 32] = "IssueNo";
                    GrdSummary[0, 33] = "Material Issue";
                    GrdSummary[1, 33] = "IssueDate";
                    GrdSummary[0, 34] = "Material Issue";
                    GrdSummary[1, 34] = "ItemCode";
                    GrdSummary[0, 35] = "Material Issue";
                    GrdSummary[1, 35] = "ItemName";
                    GrdSummary[0, 36] = "Material Issue";
                    GrdSummary[1, 36] = "Quantity";
                    GrdSummary[0, 37] = "Material Issue";
                    GrdSummary[1, 37] = "Uom";
                    GrdSummary[0, 38] = "Material Issue";
                    GrdSummary[1, 38] = "Part NO";
                    GrdSummary[0, 39] = "Material Issue";
                    GrdSummary[1, 39] = "Jobcard No";
                    GrdSummary[0, 40] = "Material Issue";
                    GrdSummary[1, 40] = "RM Lot No";


                    GrdSummary[0, 41] = "Production Entry Inhouse";
                    GrdSummary[1, 41] = "Production Entry No";
                    GrdSummary[0, 42] = "Production Entry Inhouse";
                    GrdSummary[1, 42] = "Date";
                    GrdSummary[0, 43] = "Production Entry Inhouse";
                    GrdSummary[1, 43] = "Inspection No";
                    GrdSummary[0, 44] = "Production Entry Inhouse";
                    GrdSummary[1, 44] = "Inspection Date";
                    GrdSummary[0, 45] = "Production Entry Inhouse";
                    GrdSummary[1, 45] = "Jobcard No";
                    GrdSummary[0, 46] = "Production Entry Inhouse";
                    GrdSummary[1, 46] = "Ret.Item Code";
                    GrdSummary[0, 47] = "Production Entry Inhouse";
                    GrdSummary[1, 47] = "Ret.Item Name";
                    GrdSummary[0, 48] = "Production Entry Inhouse";
                    GrdSummary[1, 48] = "Qty";
                    GrdSummary[0, 49] = "Production Entry Inhouse";
                    GrdSummary[1, 49] = "Uom";
                    GrdSummary[0, 50] = "Production Entry Inhouse";
                    GrdSummary[1, 50] = "OpNo";
                    GrdSummary[0, 51] = "Production Entry Inhouse";
                    GrdSummary[1, 51] = "Operator Name";


                    GrdSummary[0, 52] = "Subcontractor DC";
                    GrdSummary[1, 52] = "Dc No";
                    GrdSummary[0, 53] = "Subcontractor DC";
                    GrdSummary[1, 53] = "Dc Date";
                    GrdSummary[0, 54] = "Subcontractor DC";
                    GrdSummary[1, 54] = "Jobcard No";
                    GrdSummary[0, 55] = "Subcontractor DC";
                    GrdSummary[1, 55] = "Qty";
                    GrdSummary[0, 56] = "Subcontractor DC";
                    GrdSummary[1, 56] = "Uom";
                    GrdSummary[0, 57] = "Subcontractor DC";
                    GrdSummary[1, 57] = "RetItemCode";
                    GrdSummary[0, 58] = "Subcontractor DC";
                    GrdSummary[1, 58] = "RetItemName";
                    GrdSummary[0, 59] = "Subcontractor DC";
                    GrdSummary[1, 59] = "OpNo";




                    GrdSummary[0, 60] = "Subcontractor Inspection";
                    GrdSummary[1, 60] = "Inspection No";
                    GrdSummary[0, 61] = "Subcontractor Inspection";
                    GrdSummary[1, 61] = "Date";
                    GrdSummary[0, 62] = "Subcontractor Inspection";
                    GrdSummary[1, 62] = "GRN No";
                    GrdSummary[0, 63] = "Subcontractor Inspection";
                    GrdSummary[1, 63] = "GRN Dt";
                    GrdSummary[0, 64] = "Subcontractor Inspection";
                    GrdSummary[1, 64] = "JobCard No";
                    GrdSummary[0, 65] = "Subcontractor Inspection";
                    GrdSummary[1, 65] = "SC Code";
                    GrdSummary[0, 66] = "Subcontractor Inspection";
                    GrdSummary[1, 66] = "Prod Code";
                    GrdSummary[0, 67] = "Subcontractor Inspection";
                    GrdSummary[1, 67] = "Accpt Qty";


                    GrdSummary[0, 68] = "Final Inspection";
                    GrdSummary[1, 68] = "Inspection No";
                    GrdSummary[0, 69] = "Final Inspection";
                    GrdSummary[1, 69] = "Date";
                    GrdSummary[0, 70] = "Final Inspection";
                    GrdSummary[1, 70] = "Jobcard No";
                    GrdSummary[0, 71] = "Final Inspection";
                    GrdSummary[1, 71] = "Part Code";
                    GrdSummary[0, 72] = "Final Inspection";
                    GrdSummary[1, 72] = "Qty";
                    GrdSummary[0, 73] = "Final Inspection";
                    GrdSummary[1, 73] = "Uom";


                    GrdSummary[0, 74] = "Invoice Details";
                    GrdSummary[1, 74] = "Invoice No";
                    GrdSummary[0, 75] = "Invoice Details";
                    GrdSummary[1, 75] = "Invoice Date";
                    GrdSummary[0, 76] = "Invoice Details";
                    GrdSummary[1, 76] = "Jobcard No";
                    GrdSummary[0, 77] = "Invoice Details";
                    GrdSummary[1, 77] = "Part Code";
                    GrdSummary[0, 78] = "Invoice Details";
                    GrdSummary[1, 78] = "Customer PartNo";
                    GrdSummary[0, 79] = "Invoice Details";
                    GrdSummary[1, 79] = "Qty";
                    GrdSummary[0, 80] = "Invoice Details";
                    GrdSummary[1, 80] = "Uom";
                    GrdSummary[0, 81] = "Invoice Details";
                    GrdSummary[1, 81] = "InvoiceQty";
                    GrdSummary[0, 82] = "Invoice Details";
                    GrdSummary[1, 82] = "InvoiceUom";
                    GrdSummary[0, 83] = "Invoice Details";
                    GrdSummary[1, 83] = "PDI No";


                    GrdSummary.Rows.Add();

                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "Material Inward", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 1] = dt.Rows[i]["GrnNo"];
                            GrdSummary[i + 2, 2] = dt.Rows[i]["GrnDate"];
                            GrdSummary[i + 2, 3] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 4] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 5] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 6] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 7] = dt.Rows[i]["BatchNo"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();

                        }
                    }
                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "RMConversion Material Issue1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 8] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 9] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 10] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 11] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 12] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 13] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "RM Conversion Entry1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 14] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 15] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 16] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 17] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 18] = dt.Rows[i]["Qty"];
                            GrdSummary[i + 2, 19] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "RMConversion Material Issue2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 20] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 21] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 22] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 23] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 24] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 25] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "RM Conversion Entry2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 26] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 27] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 28] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 29] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 30] = dt.Rows[i]["Qty"];
                            GrdSummary[i + 2, 31] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "Material Issue", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            if (dt.Rows[i]["IssueNo"] != "")
                            {
                                GrdSummary[i + 2, 32] = dt.Rows[i]["IssueNo"];
                                GrdSummary[i + 2, 33] = dt.Rows[i]["IssueDate"];
                                GrdSummary[i + 2, 34] = dt.Rows[i]["ItemCode"];
                                GrdSummary[i + 2, 35] = dt.Rows[i]["ItemName"];
                                GrdSummary[i + 2, 36] = dt.Rows[i]["Quantity"];
                                GrdSummary[i + 2, 37] = dt.Rows[i]["UOM"];
                                GrdSummary[i + 2, 38] = dt.Rows[i]["PartCode"];
                                GrdSummary[i + 2, 39] = dt.Rows[i]["JobCardNo"];
                                GrdSummary[i + 2, 40] = dt.Rows[i]["lotno"];
                            }


                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    string grnno2 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);


                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "InprocessInspection", MdlAuto.StrAccYear, grnno2, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 41] = dt.Rows[i]["ProductionNo"];
                            GrdSummary[i + 2, 42] = dt.Rows[i]["ProductionDate"];
                            GrdSummary[i + 2, 43] = dt.Rows[i]["InspectionNo"];
                            GrdSummary[i + 2, 44] = dt.Rows[i]["InspectDate"];
                            GrdSummary[i + 2, 45] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 46] = dt.Rows[i]["OperationCode"];
                            GrdSummary[i + 2, 47] = dt.Rows[i]["RetItemName"];
                            GrdSummary[i + 2, 48] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 49] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 50] = dt.Rows[i]["OpNo"];
                            GrdSummary[i + 2, 51] = dt.Rows[i]["OperatorName"];

                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    dt3 = BL.SelectInvoiceTracability(TxtItemCode.Text, "SubcontractorDC", MdlAuto.StrAccYear, "", TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt3.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt3.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 52] = dt3.Rows[i]["DesMemoNo"];
                            GrdSummary[i + 2, 53] = dt3.Rows[i]["DesMemoDate"];
                            GrdSummary[i + 2, 54] = dt3.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 55] = dt3.Rows[i]["QTY"];
                            GrdSummary[i + 2, 56] = dt3.Rows[i]["UOM"];
                            GrdSummary[i + 2, 57] = dt3.Rows[i]["RetItemCode"];
                            GrdSummary[i + 2, 58] = dt3.Rows[i]["RetItemName"];
                            GrdSummary[i + 2, 59] = dt3.Rows[i]["OpNo"];


                            if (dt3.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }

                    }




                    string grnno4 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);

                    dt2 = BL.SelectInvoiceTracability(TxtItemCode.Text, "SCInspection", MdlAuto.StrAccYear, grnno4, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt2.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt2.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 60] = dt2.Rows[i]["InspNo"];
                            GrdSummary[i + 2, 61] = dt2.Rows[i]["InspDt"];
                            GrdSummary[i + 2, 62] = dt2.Rows[i]["GRNNo"];
                            GrdSummary[i + 2, 63] = dt2.Rows[i]["GRNDt"];
                            GrdSummary[i + 2, 64] = dt2.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 65] = dt2.Rows[i]["SCCode"];
                            GrdSummary[i + 2, 66] = dt2.Rows[i]["ProdCode"];
                            GrdSummary[i + 2, 67] = dt2.Rows[i]["AccptQty"];


                            if (dt2.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    string grnno5 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);

                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "FinalInspection", MdlAuto.StrAccYear, grnno5, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 68] = dt.Rows[i]["InspNo"];
                            GrdSummary[i + 2, 69] = dt.Rows[i]["InspDt"];
                            GrdSummary[i + 2, 70] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 71] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 72] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 73] = dt.Rows[i]["UOM"];



                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    string grnno6 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);

                    dt = BL.SelectInvoiceTracability(TxtItemCode.Text, "Invoice", MdlAuto.StrAccYear, grnno6, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 74] = dt.Rows[i]["invoiceno"];
                            GrdSummary[i + 2, 75] = dt.Rows[i]["InvoiceDate"];
                            GrdSummary[i + 2, 76] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 77] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 78] = dt.Rows[i]["CustomerPartNo"];
                            GrdSummary[i + 2, 79] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 80] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 81] = dt.Rows[i]["Invoiceqty"];
                            GrdSummary[i + 2, 82] = dt.Rows[i]["InvoiceUom"];
                            GrdSummary[i + 2, 83] = dt.Rows[i]["PreDespatchNo"];

                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor5"];

                    this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor6"];

                    this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[21].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[22].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[23].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[24].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[25].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[26].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[27].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[28].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[29].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[30].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[31].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[32].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[33].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[34].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[35].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[36].Style = this.GrdSummary.Styles["ColumnColor5"];

                    this.GrdSummary.Cols[37].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[38].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[39].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[40].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[41].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[42].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[43].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[44].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[45].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[46].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[47].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[48].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[49].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[50].Style = this.GrdSummary.Styles["ColumnColor4"];


                    this.GrdSummary.Cols[51].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[52].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[53].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[54].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[55].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[56].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[57].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[58].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[59].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[60].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[61].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[62].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[63].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[64].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[65].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[66].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[67].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[68].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[69].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[70].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[71].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[72].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[73].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[74].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[75].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[76].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[77].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[78].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[79].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[80].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[81].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[82].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[83].Style = this.GrdSummary.Styles["ColumnColor4"];

                    GrdSummary.AllowMerging = AllowMergingEnum.Free;

                    GrdSummary.Rows[0].AllowMerging = true;
                    GrdSummary.Rows[1].AllowMerging = true;
                    GrdSummary.Rows[2].AllowMerging = true;
                    GrdSummary.Cols[0].AllowMerging = true;
                    GrdSummary.Cols[1].AllowMerging = true;
                    GrdSummary.Cols[2].AllowMerging = true;
                    GrdSummary.Cols[3].AllowMerging = true;
                    GrdSummary.Cols[4].AllowMerging = true;
                    GrdSummary.Cols[5].AllowMerging = true;
                    GrdSummary.Cols[6].AllowMerging = true;
                    GrdSummary.Cols[7].AllowMerging = true;
                    GrdSummary.Cols[8].AllowMerging = true;
                    GrdSummary.Cols[9].AllowMerging = true;
                    GrdSummary.Cols[10].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[11].AllowMerging = true;
                    GrdSummary.Cols[12].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[15].AllowMerging = true;
                    GrdSummary.Cols[16].AllowMerging = true;
                    GrdSummary.Cols[17].AllowMerging = true;
                    GrdSummary.Cols[18].AllowMerging = true;
                    GrdSummary.Cols[19].AllowMerging = true;
                    GrdSummary.Cols[20].AllowMerging = true;
                    GrdSummary.Cols[21].AllowMerging = true;

                    GrdSummary.Cols[22].AllowMerging = true;
                    GrdSummary.Cols[23].AllowMerging = true;
                    GrdSummary.Cols[24].AllowMerging = true;
                    GrdSummary.Cols[25].AllowMerging = true;
                    GrdSummary.Cols[26].AllowMerging = true;
                    GrdSummary.Cols[27].AllowMerging = true;
                    GrdSummary.Cols[28].AllowMerging = true;
                    GrdSummary.Cols[29].AllowMerging = true;
                    GrdSummary.Cols[30].AllowMerging = true;

                    GrdSummary.Cols[31].AllowMerging = true;
                    GrdSummary.Cols[32].AllowMerging = true;
                    GrdSummary.Cols[33].AllowMerging = true;
                    GrdSummary.Cols[34].AllowMerging = true;
                    GrdSummary.Cols[35].AllowMerging = true;
                    GrdSummary.Cols[36].AllowMerging = true;
                    GrdSummary.Cols[37].AllowMerging = true;
                    GrdSummary.Cols[38].AllowMerging = true;
                    GrdSummary.Cols[39].AllowMerging = true;

                    GrdSummary.Cols[40].AllowMerging = true;
                    GrdSummary.Cols[41].AllowMerging = true;
                    GrdSummary.Cols[42].AllowMerging = true;
                    GrdSummary.Cols[43].AllowMerging = true;
                    GrdSummary.Cols[44].AllowMerging = true;
                    GrdSummary.Cols[45].AllowMerging = true;
                    GrdSummary.Cols[46].AllowMerging = true;
                    GrdSummary.Cols[47].AllowMerging = true;
                    GrdSummary.Cols[48].AllowMerging = true;

                    GrdSummary.Cols[49].AllowMerging = true;

                    GrdSummary.Cols[50].AllowMerging = true;
                    GrdSummary.Cols[51].AllowMerging = true;
                    GrdSummary.Cols[52].AllowMerging = true;
                    GrdSummary.Cols[53].AllowMerging = true;
                    GrdSummary.Cols[54].AllowMerging = true;
                    GrdSummary.Cols[55].AllowMerging = true;

                    GrdSummary.Cols[56].AllowMerging = true;
                    GrdSummary.Cols[57].AllowMerging = true;
                    GrdSummary.Cols[58].AllowMerging = true;
                    GrdSummary.Cols[59].AllowMerging = true;
                    GrdSummary.Cols[60].AllowMerging = true;
                    GrdSummary.Cols[61].AllowMerging = true;
                    GrdSummary.Cols[62].AllowMerging = true;
                    GrdSummary.Cols[63].AllowMerging = true;


                    GrdSummary.Cols[64].AllowMerging = true;
                    GrdSummary.Cols[65].AllowMerging = true;
                    GrdSummary.Cols[66].AllowMerging = true;
                    GrdSummary.Cols[67].AllowMerging = true;
                    GrdSummary.Cols[68].AllowMerging = true;
                    GrdSummary.Cols[69].AllowMerging = true;
                    GrdSummary.Cols[70].AllowMerging = true;
                    GrdSummary.Cols[71].AllowMerging = true;

                    GrdSummary.Cols[72].AllowMerging = true;
                    GrdSummary.Cols[73].AllowMerging = true;
                    GrdSummary.Cols[74].AllowMerging = true;
                    GrdSummary.Cols[75].AllowMerging = true;
                    GrdSummary.Cols[76].AllowMerging = true;
                    GrdSummary.Cols[77].AllowMerging = true;
                    GrdSummary.Cols[78].AllowMerging = true;
                    GrdSummary.Cols[79].AllowMerging = true;
                    GrdSummary.Cols[80].AllowMerging = true;
                    GrdSummary.Cols[81].AllowMerging = true;
                    GrdSummary.Cols[82].AllowMerging = true;

                    GrdSummary.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                    GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                    GrdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.Red;
                    cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                    SW.SWRowHeaderNoComp(GrdSummary);
                    GrdSummary.AutoSizeCols();
                    Cursor.Current = Cursors.Default;
                }


                else if (CmbType.Text == "GRN Wise")
                {
                    Cursor.Current = Cursors.WaitCursor;
                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc2.BackColor = Color.BurlyWood;

                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightPink;

                    C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor8");
                    cc7.BackColor = Color.LightSkyBlue;

                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                    cc4.BackColor = Color.LightYellow;

                    C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor7");
                    cc5.BackColor = Color.LightGreen;
                

       

                    

                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 2;
                    GrdSummary.Rows.Fixed = 2;
                    GrdSummary.Cols.Count = 84;
                    GrdSummary[0, 0] = "SL.No";
                    GrdSummary[1, 0] = "SL NO";
                    GrdSummary[0, 1] = "Material Inward";
                    GrdSummary[1, 1] = "GrnNo";
                    GrdSummary[0, 2] = "Material Inward";
                    GrdSummary[1, 2] = "GrnDate";
                    GrdSummary[0, 3] = "Material Inward";
                    GrdSummary[1, 3] = "ItemCode";
                    GrdSummary[0, 4] = "Material Inward";
                    GrdSummary[1, 4] = "ItemName";
                    GrdSummary[0, 5] = "Material Inward";
                    GrdSummary[1, 5] = "Quantity";
                    GrdSummary[0, 6] = "Material Inward";
                    GrdSummary[1, 6] = "Uom";
                    GrdSummary[0, 7] = "Material Inward";
                    GrdSummary[1, 7] = "LotNo";

                    GrdSummary[0, 8] = "RM Conversion Issue1";
                    GrdSummary[1, 8] = "Issue No";
                    GrdSummary[0, 9] = "RM Conversion Issue1";
                    GrdSummary[1, 9] = "Issue Date";
                    GrdSummary[0, 10] = "RM Conversion Issue1";
                    GrdSummary[1, 10] = "ItemCode";
                    GrdSummary[0, 11] = "RM Conversion Issue1";
                    GrdSummary[1, 11] = "ItemName";
                    GrdSummary[0, 12] = "RM Conversion Issue1";
                    GrdSummary[1, 12] = "Quantity";
                    GrdSummary[0, 13] = "RM Conversion Issue1";
                    GrdSummary[1, 13] = "Uom";

                    GrdSummary[0, 14] = "RM Conversion Entry1";
                    GrdSummary[1, 14] = "Entry No";
                    GrdSummary[0, 15] = "RM Conversion Entry1";
                    GrdSummary[1, 15] = "Entry Date";
                    GrdSummary[0, 16] = "RM Conversion Entry1";
                    GrdSummary[1, 16] = "ItemCode";
                    GrdSummary[0, 17] = "RM Conversion Entry1";
                    GrdSummary[1, 17] = "ItemName";
                    GrdSummary[0, 18] = "RM Conversion Entry1";
                    GrdSummary[1, 18] = "Quantity";
                    GrdSummary[0, 19] = "RM Conversion Entry1";
                    GrdSummary[1, 19] = "Uom";


                    GrdSummary[0, 20] = "RM Conversion Issue2";
                    GrdSummary[1, 20] = "Issue No";
                    GrdSummary[0, 21] = "RM Conversion Issue2";
                    GrdSummary[1, 21] = "Issue Date";
                    GrdSummary[0, 22] = "RM Conversion Issue2";
                    GrdSummary[1, 22] = "ItemCode";
                    GrdSummary[0, 23] = "RM Conversion Issue2";
                    GrdSummary[1, 23] = "ItemName";
                    GrdSummary[0, 24] = "RM Conversion Issue2";
                    GrdSummary[1, 24] = "Quantity";
                    GrdSummary[0, 25] = "RM Conversion Issue2";
                    GrdSummary[1, 25] = "Uom";

                    GrdSummary[0, 26] = "RM Conversion Entry2";
                    GrdSummary[1, 26] = "Entry No";
                    GrdSummary[0, 27] = "RM Conversion Entry2";
                    GrdSummary[1, 27] = "Entry Date";
                    GrdSummary[0, 28] = "RM Conversion Entry2";
                    GrdSummary[1, 28] = "ItemCode";
                    GrdSummary[0, 29] = "RM Conversion Entry2";
                    GrdSummary[1, 29] = "ItemName";
                    GrdSummary[0, 30] = "RM Conversion Entry2";
                    GrdSummary[1, 30] = "Quantity";
                    GrdSummary[0, 31] = "RM Conversion Entry2";
                    GrdSummary[1, 31] = "Uom";

                    GrdSummary[0, 32] = "Material Issue";
                    GrdSummary[1, 32] = "IssueNo";
                    GrdSummary[0, 33] = "Material Issue";
                    GrdSummary[1, 33] = "IssueDate";
                    GrdSummary[0, 34] = "Material Issue";
                    GrdSummary[1, 34] = "ItemCode";
                    GrdSummary[0, 35] = "Material Issue";
                    GrdSummary[1, 35] = "ItemName";
                    GrdSummary[0, 36] = "Material Issue";
                    GrdSummary[1, 36] = "Quantity";
                    GrdSummary[0, 37] = "Material Issue";
                    GrdSummary[1, 37] = "Uom";
                    GrdSummary[0, 38] = "Material Issue";
                    GrdSummary[1, 38] = "Part NO";
                    GrdSummary[0, 39] = "Material Issue";
                    GrdSummary[1, 39] = "Jobcard No";
                    GrdSummary[0, 40] = "Material Issue";
                    GrdSummary[1, 40] = "RM Lot No";


                    GrdSummary[0, 41] = "Production Entry Inhouse";
                    GrdSummary[1, 41] = "Production Entry No";
                    GrdSummary[0, 42] = "Production Entry Inhouse";
                    GrdSummary[1, 42] = "Date";
                    GrdSummary[0, 43] = "Production Entry Inhouse";
                    GrdSummary[1, 43] = "Inspection No";
                    GrdSummary[0, 44] = "Production Entry Inhouse";
                    GrdSummary[1, 44] = "Inspection Date";
                    GrdSummary[0, 45] = "Production Entry Inhouse";
                    GrdSummary[1, 45] = "Jobcard No";
                    GrdSummary[0, 46] = "Production Entry Inhouse";
                    GrdSummary[1, 46] = "Ret.Item Code";
                    GrdSummary[0, 47] = "Production Entry Inhouse";
                    GrdSummary[1, 47] = "Ret.Item Name";
                    GrdSummary[0, 48] = "Production Entry Inhouse";
                    GrdSummary[1, 48] = "Qty";
                    GrdSummary[0, 49] = "Production Entry Inhouse";
                    GrdSummary[1, 49] = "Uom";
                    GrdSummary[0, 50] = "Production Entry Inhouse";
                    GrdSummary[1, 50] = "OpNo";
                    GrdSummary[0, 51] = "Production Entry Inhouse";
                    GrdSummary[1, 51] = "Operator Name";


                    GrdSummary[0, 52] = "Subcontractor DC";
                    GrdSummary[1, 52] = "Dc No";
                    GrdSummary[0, 53] = "Subcontractor DC";
                    GrdSummary[1, 53] = "Dc Date";
                    GrdSummary[0, 54] = "Subcontractor DC";
                    GrdSummary[1, 54] = "Jobcard No";
                    GrdSummary[0, 55] = "Subcontractor DC";
                    GrdSummary[1, 55] = "Qty";
                    GrdSummary[0, 56] = "Subcontractor DC";
                    GrdSummary[1, 56] = "Uom";
                    GrdSummary[0, 57] = "Subcontractor DC";
                    GrdSummary[1, 57] = "RetItemCode";
                    GrdSummary[0, 58] = "Subcontractor DC";
                    GrdSummary[1, 58] = "RetItemName";
                    GrdSummary[0, 59] = "Subcontractor DC";
                    GrdSummary[1, 59] = "OpNo";




                    GrdSummary[0, 60] = "Subcontractor Inspection";
                    GrdSummary[1, 60] = "Inspection No";
                    GrdSummary[0, 61] = "Subcontractor Inspection";
                    GrdSummary[1, 61] = "Date";
                    GrdSummary[0, 62] = "Subcontractor Inspection";
                    GrdSummary[1, 62] = "GRN No";
                    GrdSummary[0, 63] = "Subcontractor Inspection";
                    GrdSummary[1, 63] = "GRN Dt";
                    GrdSummary[0, 64] = "Subcontractor Inspection";
                    GrdSummary[1, 64] = "JobCard No";
                    GrdSummary[0, 65] = "Subcontractor Inspection";
                    GrdSummary[1, 65] = "SC Code";
                    GrdSummary[0, 66] = "Subcontractor Inspection";
                    GrdSummary[1, 66] = "Prod Code";
                    GrdSummary[0, 67] = "Subcontractor Inspection";
                    GrdSummary[1, 67] = "Accpt Qty";


                    GrdSummary[0, 68] = "Final Inspection";
                    GrdSummary[1, 68] = "Inspection No";
                    GrdSummary[0, 69] = "Final Inspection";
                    GrdSummary[1, 69] = "Date";
                    GrdSummary[0, 70] = "Final Inspection";
                    GrdSummary[1, 70] = "Jobcard No";
                    GrdSummary[0, 71] = "Final Inspection";
                    GrdSummary[1, 71] = "Part Code";
                    GrdSummary[0, 72] = "Final Inspection";
                    GrdSummary[1, 72] = "Qty";
                    GrdSummary[0, 73] = "Final Inspection";
                    GrdSummary[1, 73] = "Uom";


                    GrdSummary[0, 74] = "Invoice Details";
                    GrdSummary[1, 74] = "Invoice No";
                    GrdSummary[0, 75] = "Invoice Details";
                    GrdSummary[1, 75] = "Invoice Date";
                    GrdSummary[0, 76] = "Invoice Details";
                    GrdSummary[1, 76] = "Jobcard No";
                    GrdSummary[0, 77] = "Invoice Details";
                    GrdSummary[1, 77] = "Part Code";
                    GrdSummary[0, 78] = "Invoice Details";
                    GrdSummary[1, 78] = "Customer PartNo";
                    GrdSummary[0, 79] = "Invoice Details";
                    GrdSummary[1, 79] = "Qty";
                    GrdSummary[0, 80] = "Invoice Details";
                    GrdSummary[1, 80] = "Uom";
                    GrdSummary[0, 81] = "Invoice Details";
                    GrdSummary[1, 81] = "InvoiceQty";
                    GrdSummary[0, 82] = "Invoice Details";
                    GrdSummary[1, 82] = "InvoiceUom";
                    GrdSummary[0, 83] = "Invoice Details";
                    GrdSummary[1, 83] = "PDI No";


                    GrdSummary.Rows.Add();
                    Double a = 0.00; Double a1 = 0.00; Double a2 = 0.00; Double a3 = 0.00; Double a4 = 0.00; Double a5 = 0.00; Double a6 = 0.00; Double a7 = 0.00; Double a8 = 0.00; Double a9 = 0.00;Double a10 = 0.00;
                    Double a11 = 0.00;
                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "Material Inward", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                      
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 1] = dt.Rows[i]["GrnNo"];
                            GrdSummary[i + 2, 2] = dt.Rows[i]["GrnDate"];
                            GrdSummary[i + 2, 3] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 4] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 5] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 6] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 7] = dt.Rows[i]["BatchNo"];
                            a = a + Convert.ToDouble(dt.Rows[i]["Quantity"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                       
                    }
                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "RMConversion Material Issue1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                      
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 8] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 9] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 10] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 11] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 12] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 13] = dt.Rows[i]["UOM"];
                            a1 = a1 + Convert.ToDouble(dt.Rows[i]["Quantity"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                       
                    }
                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "RM Conversion Entry1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                  
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 14] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 15] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 16] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 17] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 18] = dt.Rows[i]["Qty"];
                            GrdSummary[i + 2, 19] = dt.Rows[i]["UOM"];
                            a2 = a2 + Convert.ToDouble(dt.Rows[i]["Qty"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                       
                    }
                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "RMConversion Material Issue2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                    
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 20] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 21] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 22] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 23] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 24] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 25] = dt.Rows[i]["UOM"];
                            a3= a3 + Convert.ToDouble(dt.Rows[i]["Quantity"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                       
                       
                    }
                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "RM Conversion Entry2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                       
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 26] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 27] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 28] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 29] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 30] = dt.Rows[i]["Qty"];
                            GrdSummary[i + 2, 31] = dt.Rows[i]["UOM"];
                            a4 = a4 + Convert.ToDouble(dt.Rows[i]["Qty"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                     
                    }
                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "Material Issue", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            if (dt.Rows[i]["IssueNo"] != "")
                            {
                                GrdSummary[i + 2, 32] = dt.Rows[i]["IssueNo"];
                                GrdSummary[i + 2, 33] = dt.Rows[i]["IssueDate"];
                                GrdSummary[i + 2, 34] = dt.Rows[i]["ItemCode"];
                                GrdSummary[i + 2, 35] = dt.Rows[i]["ItemName"];
                                GrdSummary[i + 2, 36] = dt.Rows[i]["Quantity"];
                                GrdSummary[i + 2, 37] = dt.Rows[i]["UOM"];
                                GrdSummary[i + 2, 38] = dt.Rows[i]["PartCode"];
                                GrdSummary[i + 2, 39] = dt.Rows[i]["JobCardNo"];
                                GrdSummary[i + 2, 40] = dt.Rows[i]["lotno"];

                            }
                            a5 = a5 + Convert.ToDouble(dt.Rows[i]["Quantity"]);

                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                  
                    }

                    //string grnno2 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);


                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "InprocessInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 41] = dt.Rows[i]["ProductionNo"];
                            GrdSummary[i + 2, 42] = dt.Rows[i]["ProductionDate"];
                            GrdSummary[i + 2, 43] = dt.Rows[i]["InspectionNo"];
                            GrdSummary[i + 2, 44] = dt.Rows[i]["InspectDate"];
                            GrdSummary[i + 2, 45] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 46] = dt.Rows[i]["OperationCode"];
                            GrdSummary[i + 2, 47] = dt.Rows[i]["RetItemName"];
                            GrdSummary[i + 2, 48] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 49] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 50] = dt.Rows[i]["OpNo"];
                            GrdSummary[i + 2, 51] = dt.Rows[i]["OperatorName"];
                            a6 = a6 + Convert.ToDouble(dt.Rows[i]["QTY"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                     
                    }

                    dt3 = BL.SelectGRNTracability(TxtItemCode.Text, "SubcontractorDC", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt3.Rows.Count > 0)
                    {
                   
                        for (int i = 0; i < dt3.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 52] = dt3.Rows[i]["DesMemoNo"];
                            GrdSummary[i + 2, 53] = dt3.Rows[i]["DesMemoDate"];
                            GrdSummary[i + 2, 54] = dt3.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 55] = dt3.Rows[i]["QTY"];
                            GrdSummary[i + 2, 56] = dt3.Rows[i]["UOM"];
                            GrdSummary[i + 2, 57] = dt3.Rows[i]["RetItemCode"];
                            GrdSummary[i + 2, 58] = dt3.Rows[i]["RetItemName"];
                            GrdSummary[i + 2, 59] = dt3.Rows[i]["OpNo"];
                            a7 = a7 + Convert.ToDouble(dt3.Rows[i]["QTY"]);

                            if (dt3.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                   
                       

                    }




                    //  string grnno4 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);

                    dt2 = BL.SelectGRNTracability(TxtItemCode.Text, "SCInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt2.Rows.Count > 0)
                    {
                       
                        for (int i = 0; i < dt2.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 60] = dt2.Rows[i]["InspNo"];
                            GrdSummary[i + 2, 61] = dt2.Rows[i]["InspDt"];
                            GrdSummary[i + 2, 62] = dt2.Rows[i]["GRNNo"];
                            GrdSummary[i + 2, 63] = dt2.Rows[i]["GRNDt"];
                            GrdSummary[i + 2, 64] = dt2.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 65] = dt2.Rows[i]["SCCode"];
                            GrdSummary[i + 2, 66] = dt2.Rows[i]["ProdCode"];
                            GrdSummary[i + 2, 67] = dt2.Rows[i]["AccptQty"];

                            a8 = a8 + Convert.ToDouble(dt2.Rows[i]["AccptQty"]);
                            if (dt2.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
  
                        
                    }

                    //   string grnno5 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);

                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "FinalInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                     
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 68] = dt.Rows[i]["InspNo"];
                            GrdSummary[i + 2, 69] = dt.Rows[i]["InspDt"];
                            GrdSummary[i + 2, 70] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 71] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 72] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 73] = dt.Rows[i]["UOM"];

                            a9 = a9 + Convert.ToDouble(dt.Rows[i]["QTY"]);

                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    
                        
                    }

                    //   string grnno6 = SW.SWGet_Name("mgrnno", "viwinvoice", "invoiceno", txtInvoiceNo.Text);

                    dt = BL.SelectGRNTracability(TxtItemCode.Text, "Invoice", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                      
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 74] = dt.Rows[i]["invoiceno"];
                            GrdSummary[i + 2, 75] = dt.Rows[i]["InvoiceDate"];
                            GrdSummary[i + 2, 76] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 77] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 78] = dt.Rows[i]["CustomerPartNo"];
                            GrdSummary[i + 2, 79] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 80] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 81] = dt.Rows[i]["Invoiceqty"];
                            GrdSummary[i + 2, 82] = dt.Rows[i]["InvoiceUom"];
                            GrdSummary[i + 2, 83] = dt.Rows[i]["PreDespatchNo"];
                            a10 = a10 + Convert.ToDouble(dt.Rows[i]["QTY"]);
                            a11 = a11 + Convert.ToDouble(dt.Rows[i]["Invoiceqty"]);
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    
                    }
                   

                    this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor5"];

                    this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor6"];

                    this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[21].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[22].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[23].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[24].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[25].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[26].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[27].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[28].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[29].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[30].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[31].Style = this.GrdSummary.Styles["ColumnColor8"];

                    this.GrdSummary.Cols[32].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[33].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[34].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[35].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[36].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[37].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[38].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[39].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[40].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[41].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[42].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[43].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[44].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[45].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[46].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[47].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[48].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[49].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[50].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[51].Style = this.GrdSummary.Styles["ColumnColor5"];

                    this.GrdSummary.Cols[52].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[53].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[54].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[55].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[56].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[57].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[58].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[59].Style = this.GrdSummary.Styles["ColumnColor6"];

                    this.GrdSummary.Cols[60].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[61].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[62].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[63].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[64].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[65].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[66].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[67].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[68].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[69].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[70].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[71].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[72].Style = this.GrdSummary.Styles["ColumnColor8"];
                    this.GrdSummary.Cols[73].Style = this.GrdSummary.Styles["ColumnColor8"];

                    this.GrdSummary.Cols[74].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[75].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[76].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[77].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[78].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[79].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[80].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[81].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[82].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[83].Style = this.GrdSummary.Styles["ColumnColor4"];

                    GrdSummary.AllowMerging = AllowMergingEnum.Free;

                    GrdSummary.Rows[0].AllowMerging = true;
                    GrdSummary.Rows[1].AllowMerging = true;
                    GrdSummary.Rows[2].AllowMerging = true;
                    GrdSummary.Cols[0].AllowMerging = true;
                    GrdSummary.Cols[1].AllowMerging = true;
                    GrdSummary.Cols[2].AllowMerging = true;
                    GrdSummary.Cols[3].AllowMerging = true;
                    GrdSummary.Cols[4].AllowMerging = true;
                    GrdSummary.Cols[5].AllowMerging = true;
                    GrdSummary.Cols[6].AllowMerging = true;
                    GrdSummary.Cols[7].AllowMerging = true;
                    GrdSummary.Cols[8].AllowMerging = true;
                    GrdSummary.Cols[9].AllowMerging = true;
                    GrdSummary.Cols[10].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[11].AllowMerging = true;
                    GrdSummary.Cols[12].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[15].AllowMerging = true;
                    GrdSummary.Cols[16].AllowMerging = true;
                    GrdSummary.Cols[17].AllowMerging = true;
                    GrdSummary.Cols[18].AllowMerging = true;
                    GrdSummary.Cols[19].AllowMerging = true;
                    GrdSummary.Cols[20].AllowMerging = true;
                    GrdSummary.Cols[21].AllowMerging = true;

                    GrdSummary.Cols[22].AllowMerging = true;
                    GrdSummary.Cols[23].AllowMerging = true;
                    GrdSummary.Cols[24].AllowMerging = true;
                    GrdSummary.Cols[25].AllowMerging = true;
                    GrdSummary.Cols[26].AllowMerging = true;
                    GrdSummary.Cols[27].AllowMerging = true;
                    GrdSummary.Cols[28].AllowMerging = true;
                    GrdSummary.Cols[29].AllowMerging = true;
                    GrdSummary.Cols[30].AllowMerging = true;

                    GrdSummary.Cols[31].AllowMerging = true;
                    GrdSummary.Cols[32].AllowMerging = true;
                    GrdSummary.Cols[33].AllowMerging = true;
                    GrdSummary.Cols[34].AllowMerging = true;
                    GrdSummary.Cols[35].AllowMerging = true;
                    GrdSummary.Cols[36].AllowMerging = true;
                    GrdSummary.Cols[37].AllowMerging = true;
                    GrdSummary.Cols[38].AllowMerging = true;
                    GrdSummary.Cols[39].AllowMerging = true;

                    GrdSummary.Cols[40].AllowMerging = true;
                    GrdSummary.Cols[41].AllowMerging = true;
                    GrdSummary.Cols[42].AllowMerging = true;
                    GrdSummary.Cols[43].AllowMerging = true;
                    GrdSummary.Cols[44].AllowMerging = true;
                    GrdSummary.Cols[45].AllowMerging = true;
                    GrdSummary.Cols[46].AllowMerging = true;
                    GrdSummary.Cols[47].AllowMerging = true;
                    GrdSummary.Cols[48].AllowMerging = true;

                    GrdSummary.Cols[49].AllowMerging = true;

                    GrdSummary.Cols[50].AllowMerging = true;
                    GrdSummary.Cols[51].AllowMerging = true;
                    GrdSummary.Cols[52].AllowMerging = true;
                    GrdSummary.Cols[53].AllowMerging = true;
                    GrdSummary.Cols[54].AllowMerging = true;
                    GrdSummary.Cols[55].AllowMerging = true;

                    GrdSummary.Cols[56].AllowMerging = true;
                    GrdSummary.Cols[57].AllowMerging = true;
                    GrdSummary.Cols[58].AllowMerging = true;
                    GrdSummary.Cols[59].AllowMerging = true;
                    GrdSummary.Cols[60].AllowMerging = true;
                    GrdSummary.Cols[61].AllowMerging = true;
                    GrdSummary.Cols[62].AllowMerging = true;
                    GrdSummary.Cols[63].AllowMerging = true;


                    GrdSummary.Cols[64].AllowMerging = true;
                    GrdSummary.Cols[65].AllowMerging = true;
                    GrdSummary.Cols[66].AllowMerging = true;
                    GrdSummary.Cols[67].AllowMerging = true;
                    GrdSummary.Cols[68].AllowMerging = true;
                    GrdSummary.Cols[69].AllowMerging = true;
                    GrdSummary.Cols[70].AllowMerging = true;
                    GrdSummary.Cols[71].AllowMerging = true;

                    GrdSummary.Cols[72].AllowMerging = true;
                    GrdSummary.Cols[73].AllowMerging = true;
                    GrdSummary.Cols[74].AllowMerging = true;
                    GrdSummary.Cols[75].AllowMerging = true;
                    GrdSummary.Cols[76].AllowMerging = true;
                    GrdSummary.Cols[77].AllowMerging = true;
                    GrdSummary.Cols[78].AllowMerging = true;
                    GrdSummary.Cols[79].AllowMerging = true;
                    GrdSummary.Cols[80].AllowMerging = true;
                    GrdSummary.Cols[81].AllowMerging = true;
                    GrdSummary.Cols[82].AllowMerging = true;

                    GrdSummary.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                    GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                    GrdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.Red;
                    cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                    SW.SWRowHeaderNoComp(GrdSummary);
                    GrdSummary.AutoSizeCols();
                    //Cursor.Current = Cursors.Default;

                    GrdSummary.Rows.Add();
                    int c1 = GrdSummary.Rows.Count;
                    GrdSummary[c1 - 1, 0] = "Total";
                    GrdSummary[c1 - 1, 5] = Convert.ToDouble(a).ToString("F2");
                    GrdSummary[c1 - 1, 12] = Convert.ToDouble(a1).ToString("F2");
                    GrdSummary[c1 - 1, 24] = Convert.ToDouble(a3).ToString("F2");
                    GrdSummary[c1 - 1, 30] = Convert.ToDouble(a4).ToString("F2");
                    GrdSummary[c1 - 1, 36] = Convert.ToDouble(a5).ToString("F2");
                    GrdSummary[c1 - 1, 48] = Convert.ToDouble(a6).ToString("F2");
                    GrdSummary[c1 - 1, 55] = Convert.ToDouble(a7).ToString("F2");
                    GrdSummary[c1 - 1, 67] = Convert.ToDouble(a8).ToString("F2");
                    GrdSummary[c1 - 1, 72] = Convert.ToDouble(a9).ToString("F2");
                    GrdSummary[c1 - 1, 79] = Convert.ToDouble(a10).ToString("F2");
                    GrdSummary[c1 - 1, 81] = Convert.ToDouble(a11).ToString("F2");
                    
           
               
                    textBox2.Text = Convert.ToDouble(Convert.ToString(a)).ToString("F2");
                    textBox2.BackColor = Color.BurlyWood;
                    textBox1.Text =Convert.ToDouble(Convert.ToString(a5)).ToString("F2");
                    textBox1.BackColor = Color.BurlyWood;
                    textBox3.Text = Convert.ToDouble(Convert.ToString(a - a5)).ToString("F2");
                    textBox3.BackColor = Color.DarkOrange;
                    textBox6.Text = Convert.ToDouble(Convert.ToString(a6)).ToString("F2");
                    textBox6.BackColor = Color.LightPink;
                    textBox5.Text = Convert.ToDouble(Convert.ToString(a10)).ToString("F2");
                    textBox5.BackColor = Color.BurlyWood;
                    textBox7.Text = Convert.ToDouble(Convert.ToString(a6 - a10)).ToString("F2");
                    textBox7.BackColor = Color.Cyan;
                    //textBox4.Text = Convert.ToDouble(Convert.ToString(a - a5)).ToString("F2");
                    //textBox4.BackColor = Color.Pink;
                }

                else
                {
                    Cursor.Current = Cursors.WaitCursor;
                    C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                    cc2.BackColor = Color.LightCyan;

                    C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                    cc3.BackColor = Color.LightSkyBlue;

                    C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor8");
                    cc3.ForeColor = Color.DeepPink;

                    C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                    cc4.BackColor = Color.Silver;

                    C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor7");
                    cc5.BackColor = Color.Pink;

                    GrdSummary.DataSource = null;
                    GrdSummary.Rows.Count = 2;
                    GrdSummary.Rows.Fixed = 2;
                    GrdSummary.Cols.Count = 84;
                    GrdSummary[0, 0] = "SL.No";
                    GrdSummary[1, 0] = "SL NO";
                    GrdSummary[0, 1] = "Material Inward";
                    GrdSummary[1, 1] = "GrnNo";
                    GrdSummary[0, 2] = "Material Inward";
                    GrdSummary[1, 2] = "GrnDate";
                    GrdSummary[0, 3] = "Material Inward";
                    GrdSummary[1, 3] = "ItemCode";
                    GrdSummary[0, 4] = "Material Inward";
                    GrdSummary[1, 4] = "ItemName";
                    GrdSummary[0, 5] = "Material Inward";
                    GrdSummary[1, 5] = "Quantity";
                    GrdSummary[0, 6] = "Material Inward";
                    GrdSummary[1, 6] = "Uom";
                    GrdSummary[0, 7] = "Material Inward";
                    GrdSummary[1, 7] = "LotNo";

                    GrdSummary[0, 8] = "RM Conversion Issue1";
                    GrdSummary[1, 8] = "Issue No";
                    GrdSummary[0, 9] = "RM Conversion Issue1";
                    GrdSummary[1, 9] = "Issue Date";
                    GrdSummary[0, 10] = "RM Conversion Issue1";
                    GrdSummary[1, 10] = "ItemCode";
                    GrdSummary[0, 11] = "RM Conversion Issue1";
                    GrdSummary[1, 11] = "ItemName";
                    GrdSummary[0, 12] = "RM Conversion Issue1";
                    GrdSummary[1, 12] = "Quantity";
                    GrdSummary[0, 13] = "RM Conversion Issue1";
                    GrdSummary[1, 13] = "Uom";

                    GrdSummary[0, 14] = "RM Conversion Entry1";
                    GrdSummary[1, 14] = "Entry No";
                    GrdSummary[0, 15] = "RM Conversion Entry1";
                    GrdSummary[1, 15] = "Entry Date";
                    GrdSummary[0, 16] = "RM Conversion Entry1";
                    GrdSummary[1, 16] = "ItemCode";
                    GrdSummary[0, 17] = "RM Conversion Entry1";
                    GrdSummary[1, 17] = "ItemName";
                    GrdSummary[0, 18] = "RM Conversion Entry1";
                    GrdSummary[1, 18] = "Quantity";
                    GrdSummary[0, 19] = "RM Conversion Entry1";
                    GrdSummary[1, 19] = "Uom";


                    GrdSummary[0, 20] = "RM Conversion Issue2";
                    GrdSummary[1, 20] = "Issue No";
                    GrdSummary[0, 21] = "RM Conversion Issue2";
                    GrdSummary[1, 21] = "Issue Date";
                    GrdSummary[0, 22] = "RM Conversion Issue2";
                    GrdSummary[1, 22] = "ItemCode";
                    GrdSummary[0, 23] = "RM Conversion Issue2";
                    GrdSummary[1, 23] = "ItemName";
                    GrdSummary[0, 24] = "RM Conversion Issue2";
                    GrdSummary[1, 24] = "Quantity";
                    GrdSummary[0, 25] = "RM Conversion Issue2";
                    GrdSummary[1, 25] = "Uom";

                    GrdSummary[0, 26] = "RM Conversion Entry2";
                    GrdSummary[1, 26] = "Entry No";
                    GrdSummary[0, 27] = "RM Conversion Entry2";
                    GrdSummary[1, 27] = "Entry Date";
                    GrdSummary[0, 28] = "RM Conversion Entry2";
                    GrdSummary[1, 28] = "ItemCode";
                    GrdSummary[0, 29] = "RM Conversion Entry2";
                    GrdSummary[1, 29] = "ItemName";
                    GrdSummary[0, 30] = "RM Conversion Entry2";
                    GrdSummary[1, 30] = "Quantity";
                    GrdSummary[0, 31] = "RM Conversion Entry2";
                    GrdSummary[1, 31] = "Uom";

                    GrdSummary[0, 32] = "Material Issue";
                    GrdSummary[1, 32] = "IssueNo";
                    GrdSummary[0, 33] = "Material Issue";
                    GrdSummary[1, 33] = "IssueDate";
                    GrdSummary[0, 34] = "Material Issue";
                    GrdSummary[1, 34] = "ItemCode";
                    GrdSummary[0, 35] = "Material Issue";
                    GrdSummary[1, 35] = "ItemName";
                    GrdSummary[0, 36] = "Material Issue";
                    GrdSummary[1, 36] = "Quantity";
                    GrdSummary[0, 37] = "Material Issue";
                    GrdSummary[1, 37] = "Uom";
                    GrdSummary[0, 38] = "Material Issue";
                    GrdSummary[1, 38] = "Part NO";
                    GrdSummary[0, 39] = "Material Issue";
                    GrdSummary[1, 39] = "Jobcard No";
                    GrdSummary[0, 40] = "Material Issue";
                    GrdSummary[1, 40] = "RM Lot No";


                    GrdSummary[0, 41] = "Production Entry Inhouse";
                    GrdSummary[1, 41] = "Production Entry No";
                    GrdSummary[0, 42] = "Production Entry Inhouse";
                    GrdSummary[1, 42] = "Date";
                    GrdSummary[0, 43] = "Production Entry Inhouse";
                    GrdSummary[1, 43] = "Inspection No";
                    GrdSummary[0, 44] = "Production Entry Inhouse";
                    GrdSummary[1, 44] = "Inspection Date";
                    GrdSummary[0, 45] = "Production Entry Inhouse";
                    GrdSummary[1, 45] = "Jobcard No";
                    GrdSummary[0, 46] = "Production Entry Inhouse";
                    GrdSummary[1, 46] = "Ret.Item Code";
                    GrdSummary[0, 47] = "Production Entry Inhouse";
                    GrdSummary[1, 47] = "Ret.Item Name";
                    GrdSummary[0, 48] = "Production Entry Inhouse";
                    GrdSummary[1, 48] = "Qty";
                    GrdSummary[0, 49] = "Production Entry Inhouse";
                    GrdSummary[1, 49] = "Uom";
                    GrdSummary[0, 50] = "Production Entry Inhouse";
                    GrdSummary[1, 50] = "OpNo";
                    GrdSummary[0, 51] = "Production Entry Inhouse";
                    GrdSummary[1, 51] = "Operator Name";


                    GrdSummary[0, 52] = "Subcontractor DC";
                    GrdSummary[1, 52] = "Dc No";
                    GrdSummary[0, 53] = "Subcontractor DC";
                    GrdSummary[1, 53] = "Dc Date";
                    GrdSummary[0, 54] = "Subcontractor DC";
                    GrdSummary[1, 54] = "Jobcard No";
                    GrdSummary[0, 55] = "Subcontractor DC";
                    GrdSummary[1, 55] = "Qty";
                    GrdSummary[0, 56] = "Subcontractor DC";
                    GrdSummary[1, 56] = "Uom";
                    GrdSummary[0, 57] = "Subcontractor DC";
                    GrdSummary[1, 57] = "RetItemCode";
                    GrdSummary[0, 58] = "Subcontractor DC";
                    GrdSummary[1, 58] = "RetItemName";
                    GrdSummary[0, 59] = "Subcontractor DC";
                    GrdSummary[1, 59] = "OpNo";




                    GrdSummary[0, 60] = "Subcontractor Inspection";
                    GrdSummary[1, 60] = "Inspection No";
                    GrdSummary[0, 61] = "Subcontractor Inspection";
                    GrdSummary[1, 61] = "Date";
                    GrdSummary[0, 62] = "Subcontractor Inspection";
                    GrdSummary[1, 62] = "GRN No";
                    GrdSummary[0, 63] = "Subcontractor Inspection";
                    GrdSummary[1, 63] = "GRN Dt";
                    GrdSummary[0, 64] = "Subcontractor Inspection";
                    GrdSummary[1, 64] = "JobCard No";
                    GrdSummary[0, 65] = "Subcontractor Inspection";
                    GrdSummary[1, 65] = "SC Code";
                    GrdSummary[0, 66] = "Subcontractor Inspection";
                    GrdSummary[1, 66] = "Prod Code";
                    GrdSummary[0, 67] = "Subcontractor Inspection";
                    GrdSummary[1, 67] = "Accpt Qty";


                    GrdSummary[0, 68] = "Final Inspection";
                    GrdSummary[1, 68] = "Inspection No";
                    GrdSummary[0, 69] = "Final Inspection";
                    GrdSummary[1, 69] = "Date";
                    GrdSummary[0, 70] = "Final Inspection";
                    GrdSummary[1, 70] = "Jobcard No";
                    GrdSummary[0, 71] = "Final Inspection";
                    GrdSummary[1, 71] = "Part Code";
                    GrdSummary[0, 72] = "Final Inspection";
                    GrdSummary[1, 72] = "Qty";
                    GrdSummary[0, 73] = "Final Inspection";
                    GrdSummary[1, 73] = "Uom";


                    GrdSummary[0, 74] = "Invoice Details";
                    GrdSummary[1, 74] = "Invoice No";
                    GrdSummary[0, 75] = "Invoice Details";
                    GrdSummary[1, 75] = "Invoice Date";
                    GrdSummary[0, 76] = "Invoice Details";
                    GrdSummary[1, 76] = "Jobcard No";
                    GrdSummary[0, 77] = "Invoice Details";
                    GrdSummary[1, 77] = "Part Code";
                    GrdSummary[0, 78] = "Invoice Details";
                    GrdSummary[1, 78] = "Customer PartNo";
                    GrdSummary[0, 79] = "Invoice Details";
                    GrdSummary[1, 79] = "Qty";
                    GrdSummary[0, 80] = "Invoice Details";
                    GrdSummary[1, 80] = "Uom";
                    GrdSummary[0, 81] = "Invoice Details";
                    GrdSummary[1, 81] = "InvoiceQty";
                    GrdSummary[0, 82] = "Invoice Details";
                    GrdSummary[1, 82] = "InvoiceUom";
                    GrdSummary[0, 83] = "Invoice Details";
                    GrdSummary[1, 83] = "PDI No";


                    GrdSummary.Rows.Add();

                    dt = BL.SelectJobTracability(TxtItemCode.Text, "Material Inward", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 1] = dt.Rows[i]["GrnNo"];
                            GrdSummary[i + 2, 2] = dt.Rows[i]["GrnDate"];
                            GrdSummary[i + 2, 3] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 4] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 5] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 6] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 7] = dt.Rows[i]["BatchNo"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectJobTracability(TxtItemCode.Text, "RMConversion Material Issue1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 8] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 9] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 10] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 11] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 12] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 13] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectJobTracability(TxtItemCode.Text, "RM Conversion Entry1", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 14] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 15] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 16] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 17] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 18] = dt.Rows[i]["Qty"];
                            GrdSummary[i + 2, 19] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectJobTracability(TxtItemCode.Text, "RMConversion Material Issue2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            Cursor.Current = Cursors.WaitCursor;
                            GrdSummary[i + 2, 20] = dt.Rows[i]["IssueNo"];
                            GrdSummary[i + 2, 21] = dt.Rows[i]["IssueDate"];
                            GrdSummary[i + 2, 22] = dt.Rows[i]["ItemCode"];
                            GrdSummary[i + 2, 23] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 24] = dt.Rows[i]["Quantity"];
                            GrdSummary[i + 2, 25] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectJobTracability(TxtItemCode.Text, "RM Conversion Entry2", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 26] = dt.Rows[i]["EntryNo"];
                            GrdSummary[i + 2, 27] = dt.Rows[i]["EntryDate"];
                            GrdSummary[i + 2, 28] = dt.Rows[i]["MaterialCode"];
                            GrdSummary[i + 2, 29] = dt.Rows[i]["ItemName"];
                            GrdSummary[i + 2, 30] = dt.Rows[i]["Qty"];
                            GrdSummary[i + 2, 31] = dt.Rows[i]["UOM"];
                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    dt = BL.SelectJobTracability(TxtItemCode.Text, "Material Issue", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {

                            if (dt.Rows[i]["IssueNo"] != "")
                            {
                                GrdSummary[i + 2, 32] = dt.Rows[i]["IssueNo"];
                                GrdSummary[i + 2, 33] = dt.Rows[i]["IssueDate"];
                                GrdSummary[i + 2, 34] = dt.Rows[i]["ItemCode"];
                                GrdSummary[i + 2, 35] = dt.Rows[i]["ItemName"];
                                GrdSummary[i + 2, 36] = dt.Rows[i]["Quantity"];
                                GrdSummary[i + 2, 37] = dt.Rows[i]["UOM"];
                                GrdSummary[i + 2, 38] = dt.Rows[i]["PartCode"];
                                GrdSummary[i + 2, 39] = dt.Rows[i]["JobCardNo"];
                                GrdSummary[i + 2, 40] = dt.Rows[i]["lotno"];
                            }


                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    dt = BL.SelectJobTracability(TxtItemCode.Text, "InprocessInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 41] = dt.Rows[i]["ProductionNo"];
                            GrdSummary[i + 2, 42] = dt.Rows[i]["ProductionDate"];
                            GrdSummary[i + 2, 43] = dt.Rows[i]["InspectionNo"];
                            GrdSummary[i + 2, 44] = dt.Rows[i]["InspectDate"];
                            GrdSummary[i + 2, 45] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 46] = dt.Rows[i]["OperationCode"];
                            GrdSummary[i + 2, 47] = dt.Rows[i]["RetItemName"];
                            GrdSummary[i + 2, 48] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 49] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 50] = dt.Rows[i]["OpNo"];
                            GrdSummary[i + 2, 51] = dt.Rows[i]["OperatorName"];

                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    dt3 = BL.SelectJobTracability(TxtItemCode.Text, "SubcontractorDC", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt3.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt3.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 52] = dt3.Rows[i]["DesMemoNo"];
                            GrdSummary[i + 2, 53] = dt3.Rows[i]["DesMemoDate"];
                            GrdSummary[i + 2, 54] = dt3.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 55] = dt3.Rows[i]["QTY"];
                            GrdSummary[i + 2, 56] = dt3.Rows[i]["UOM"];
                            GrdSummary[i + 2, 57] = dt3.Rows[i]["RetItemCode"];
                            GrdSummary[i + 2, 58] = dt3.Rows[i]["RetItemName"];
                            GrdSummary[i + 2, 59] = dt3.Rows[i]["OpNo"];


                            if (dt3.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }

                    }


                    dt2 = BL.SelectJobTracability(TxtItemCode.Text, "SCInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt2.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt2.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 60] = dt2.Rows[i]["InspNo"];
                            GrdSummary[i + 2, 61] = dt2.Rows[i]["InspDt"];
                            GrdSummary[i + 2, 62] = dt2.Rows[i]["GRNNo"];
                            GrdSummary[i + 2, 63] = dt2.Rows[i]["GRNDt"];
                            GrdSummary[i + 2, 64] = dt2.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 65] = dt2.Rows[i]["SCCode"];
                            GrdSummary[i + 2, 66] = dt2.Rows[i]["ProdCode"];
                            GrdSummary[i + 2, 67] = dt2.Rows[i]["AccptQty"];


                            if (dt2.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    dt = BL.SelectJobTracability(TxtItemCode.Text, "FinalInspection", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 68] = dt.Rows[i]["InspNo"];
                            GrdSummary[i + 2, 69] = dt.Rows[i]["InspDt"];
                            GrdSummary[i + 2, 70] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 71] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 72] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 73] = dt.Rows[i]["UOM"];



                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }

                    dt = BL.SelectJobTracability(TxtItemCode.Text, "Invoice", MdlAuto.StrAccYear, TxtSuppName.Text, TxtJobCard.Text, CmbVendorType.Text, CmbType.Text, txtPartCode.Text, txtInvoiceNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {


                            GrdSummary[i + 2, 74] = dt.Rows[i]["invoiceno"];
                            GrdSummary[i + 2, 75] = dt.Rows[i]["InvoiceDate"];
                            GrdSummary[i + 2, 76] = dt.Rows[i]["JobCardNo"];
                            GrdSummary[i + 2, 77] = dt.Rows[i]["PartCode"];
                            GrdSummary[i + 2, 78] = dt.Rows[i]["CustomerPartNo"];
                            GrdSummary[i + 2, 79] = dt.Rows[i]["QTY"];
                            GrdSummary[i + 2, 80] = dt.Rows[i]["UOM"];
                            GrdSummary[i + 2, 81] = dt.Rows[i]["Invoiceqty"];
                            GrdSummary[i + 2, 82] = dt.Rows[i]["InvoiceUom"];
                            GrdSummary[i + 2, 83] = dt.Rows[i]["PreDespatchNo"];

                            if (dt.Rows.Count > GrdSummary.Rows.Count - 2)
                                GrdSummary.Rows.Add();


                        }
                    }
                    this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor5"];

                    this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor6"];
                    this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor6"];

                    this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[21].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[22].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[23].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[24].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[25].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[26].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[27].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[28].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[29].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[30].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[31].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[32].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[33].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[34].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[35].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[36].Style = this.GrdSummary.Styles["ColumnColor5"];

                    this.GrdSummary.Cols[37].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[38].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[39].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[40].Style = this.GrdSummary.Styles["ColumnColor5"];
                    this.GrdSummary.Cols[41].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[42].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[43].Style = this.GrdSummary.Styles["ColumnColor4"];

                    this.GrdSummary.Cols[44].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[45].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[46].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[47].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[48].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[49].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[50].Style = this.GrdSummary.Styles["ColumnColor4"];


                    this.GrdSummary.Cols[51].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[52].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[53].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[54].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[55].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[56].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[57].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[58].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[59].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[60].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[61].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[62].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[63].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[64].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[65].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[66].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[67].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[68].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[69].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[70].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[71].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[72].Style = this.GrdSummary.Styles["ColumnColor7"];
                    this.GrdSummary.Cols[73].Style = this.GrdSummary.Styles["ColumnColor7"];

                    this.GrdSummary.Cols[74].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[75].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[76].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[77].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[78].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[79].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[80].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[81].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[82].Style = this.GrdSummary.Styles["ColumnColor4"];
                    this.GrdSummary.Cols[83].Style = this.GrdSummary.Styles["ColumnColor4"];

                    GrdSummary.AllowMerging = AllowMergingEnum.Free;

                    GrdSummary.Rows[0].AllowMerging = true;
                    GrdSummary.Rows[1].AllowMerging = true;
                    GrdSummary.Rows[2].AllowMerging = true;
                    GrdSummary.Cols[0].AllowMerging = true;
                    GrdSummary.Cols[1].AllowMerging = true;
                    GrdSummary.Cols[2].AllowMerging = true;
                    GrdSummary.Cols[3].AllowMerging = true;
                    GrdSummary.Cols[4].AllowMerging = true;
                    GrdSummary.Cols[5].AllowMerging = true;
                    GrdSummary.Cols[6].AllowMerging = true;
                    GrdSummary.Cols[7].AllowMerging = true;
                    GrdSummary.Cols[8].AllowMerging = true;
                    GrdSummary.Cols[9].AllowMerging = true;
                    GrdSummary.Cols[10].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[11].AllowMerging = true;
                    GrdSummary.Cols[12].AllowMerging = true;
                    GrdSummary.Cols[13].AllowMerging = true;
                    GrdSummary.Cols[14].AllowMerging = true;
                    GrdSummary.Cols[15].AllowMerging = true;
                    GrdSummary.Cols[16].AllowMerging = true;
                    GrdSummary.Cols[17].AllowMerging = true;
                    GrdSummary.Cols[18].AllowMerging = true;
                    GrdSummary.Cols[19].AllowMerging = true;
                    GrdSummary.Cols[20].AllowMerging = true;
                    GrdSummary.Cols[21].AllowMerging = true;

                    GrdSummary.Cols[22].AllowMerging = true;
                    GrdSummary.Cols[23].AllowMerging = true;
                    GrdSummary.Cols[24].AllowMerging = true;
                    GrdSummary.Cols[25].AllowMerging = true;
                    GrdSummary.Cols[26].AllowMerging = true;
                    GrdSummary.Cols[27].AllowMerging = true;
                    GrdSummary.Cols[28].AllowMerging = true;
                    GrdSummary.Cols[29].AllowMerging = true;
                    GrdSummary.Cols[30].AllowMerging = true;

                    GrdSummary.Cols[31].AllowMerging = true;
                    GrdSummary.Cols[32].AllowMerging = true;
                    GrdSummary.Cols[33].AllowMerging = true;
                    GrdSummary.Cols[34].AllowMerging = true;
                    GrdSummary.Cols[35].AllowMerging = true;
                    GrdSummary.Cols[36].AllowMerging = true;
                    GrdSummary.Cols[37].AllowMerging = true;
                    GrdSummary.Cols[38].AllowMerging = true;
                    GrdSummary.Cols[39].AllowMerging = true;

                    GrdSummary.Cols[40].AllowMerging = true;
                    GrdSummary.Cols[41].AllowMerging = true;
                    GrdSummary.Cols[42].AllowMerging = true;
                    GrdSummary.Cols[43].AllowMerging = true;
                    GrdSummary.Cols[44].AllowMerging = true;
                    GrdSummary.Cols[45].AllowMerging = true;
                    GrdSummary.Cols[46].AllowMerging = true;
                    GrdSummary.Cols[47].AllowMerging = true;
                    GrdSummary.Cols[48].AllowMerging = true;

                    GrdSummary.Cols[49].AllowMerging = true;

                    GrdSummary.Cols[50].AllowMerging = true;
                    GrdSummary.Cols[51].AllowMerging = true;
                    GrdSummary.Cols[52].AllowMerging = true;
                    GrdSummary.Cols[53].AllowMerging = true;
                    GrdSummary.Cols[54].AllowMerging = true;
                    GrdSummary.Cols[55].AllowMerging = true;

                    GrdSummary.Cols[56].AllowMerging = true;
                    GrdSummary.Cols[57].AllowMerging = true;
                    GrdSummary.Cols[58].AllowMerging = true;
                    GrdSummary.Cols[59].AllowMerging = true;
                    GrdSummary.Cols[60].AllowMerging = true;
                    GrdSummary.Cols[61].AllowMerging = true;
                    GrdSummary.Cols[62].AllowMerging = true;
                    GrdSummary.Cols[63].AllowMerging = true;


                    GrdSummary.Cols[64].AllowMerging = true;
                    GrdSummary.Cols[65].AllowMerging = true;
                    GrdSummary.Cols[66].AllowMerging = true;
                    GrdSummary.Cols[67].AllowMerging = true;
                    GrdSummary.Cols[68].AllowMerging = true;
                    GrdSummary.Cols[69].AllowMerging = true;
                    GrdSummary.Cols[70].AllowMerging = true;
                    GrdSummary.Cols[71].AllowMerging = true;

                    GrdSummary.Cols[72].AllowMerging = true;
                    GrdSummary.Cols[73].AllowMerging = true;
                    GrdSummary.Cols[74].AllowMerging = true;
                    GrdSummary.Cols[75].AllowMerging = true;
                    GrdSummary.Cols[76].AllowMerging = true;
                    GrdSummary.Cols[77].AllowMerging = true;
                    GrdSummary.Cols[78].AllowMerging = true;
                    GrdSummary.Cols[79].AllowMerging = true;
                    GrdSummary.Cols[80].AllowMerging = true;
                    GrdSummary.Cols[81].AllowMerging = true;
                    GrdSummary.Cols[82].AllowMerging = true;

                    GrdSummary.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                    GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                    GrdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                    cc1.BackColor = Color.Red;
                    cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                    SW.SWRowHeaderNoComp(GrdSummary);
                    GrdSummary.AutoSizeCols();
                    Cursor.Current = Cursors.Default;
                }
            }


            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
                Cursor.Current = Cursors.Default;
            }
        
        


    }


        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                {
                    MessageBox.Show("Please Select Invoice No");
                    return;
                }
                else if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                {
                    MessageBox.Show("Please Select Jobcard No");
                    return;
                }
                else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                {
                    MessageBox.Show("Please Select Grn No");
                    return;
                }
                //if (CmbType.Text == "Invoice WIse" && TxtJobCard.Text == "" || CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                //{
                //    MessageBox.Show("Please Select JobCard No");
                //    return;
                //}
                //else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                //{
                //    MessageBox.Show("Please Select Grn No");
                //    return;
                //}
                else
                {
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Vendor Type");
                    }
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
               
                   
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (CmbVendorType.Text != "")
                            {
                                Callsearch("ItemCode");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Select Vendor Type");
                            }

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
                  
                      if (CmbVendorType.Text != "")
                {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                            e.Handled = true;
                    }
                else
                {
                    MessageBox.Show("Select Vendor Type");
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

        }

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {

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
                //if (CmbType.Text == "Invoice WIse" && TxtJobCard.Text == "" || CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                //{
                //    MessageBox.Show("Please Select JobCard No");
                //}
                //if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                //{
                //    MessageBox.Show("Please Select Invoice No");
                //    return;
                //}
                //else if (CmbType.Text == "Invoice WIse" && TxtJobCard.Text == "" || CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                //{
                //    MessageBox.Show("Please Select JobCard No");
                //    return;
                //}

                if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                {
                    MessageBox.Show("Please Select Invoice No");
                    return;
                }
                else if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                {
                    MessageBox.Show("Please Select Jobcard No");
                    return;
                }
                //else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                //{
                //    MessageBox.Show("Please Select Grn No");
                //    return;
                //}
                //if (TxtItemCode.Text == "")
                //{
                //    MessageBox.Show("Please Select Part No");
                //}
                else
                {
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("SupplierCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Vendor Type");
                    }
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
                LblHp6.Visible = true;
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
                    
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            if (CmbVendorType.Text != "")
                            {
                                Callsearch("SupplierCode");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                                FrmV.Show(this);
                                }
                else
                {
                    MessageBox.Show("Select Vendor Type");
                }
                            }


                         
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        //TxtSuppCode.Clear();
                        TxtSuppName.Clear();
                   
               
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
                   
                       if (CmbVendorType.Text != ""){   
                            Callsearch("SupplierCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                            e.Handled = true;
                      }
                else
                {
                    MessageBox.Show("Select Vendor Type");
                }
                   
                }
                TxtSuppName.Clear();
                //  TxtSuppCode.Clear();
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
                LblHp6.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

            txtPartCode.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtJobCard.Clear();
            //TxtSuppCode.Clear();
            txtInvoiceNo.Clear();
            CmbType.SelectedIndex = 0;
            CmbVendorType.SelectedIndex = 0;
            //TxtLocName.Clear();
            dt.Clear();
            GrdPOFlx.Clear();
            GrdPOFlx.DataSource = null;
            dt.Rows.Clear();
            GrdSummary.Clear();
            GrdSummary.Rows.Count = 1;
         
          //  GrdPOFlx.Rows = 1;
            //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            //{
            //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            //}
            //if (TxtLocCode.Text == "")
            //{
            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            //}
            //CmbType.SelectedIndex = 0;

        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (CmbType.Text == "Invoice WIse" && TxtJobCard.Text == "" || CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                //{
                //    MessageBox.Show("Please Select JobCard No");
                //    return;
                //}
                //if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                //{
                //    MessageBox.Show("Please Select Invoice No");
                //    return;
                //}
                if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                {
                    MessageBox.Show("Please Select Jobcard No");
                    return;
                }
                else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                {
                    MessageBox.Show("Please Select Grn No");
                    return;
                }
                //if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                //{
                //    MessageBox.Show("Please Select JobCard No");
                //    return;
                //}
                //else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                //{
                //    MessageBox.Show("Please Select Grn No");
                //    return;
                //}            
                else
                {
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Vendor Type");
                    }
                }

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
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("Invoice");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Vendor Type");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                      if (CmbVendorType.Text != ""){
                    Callsearch("Invoice");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                    FrmV.Show(this);
                    e.Handled = true;
                          }
                else
                {
                    MessageBox.Show("Select Vendor Type");
                }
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
          
        }

        private void CmbReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }


        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSuppName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void button2_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }

        }



        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                {
                    MessageBox.Show("Please Select Invoice No");
                    return;
                }
                else if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                {
                    MessageBox.Show("Please Select Jobcard No");
                    return;
                }
                else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                {
                    MessageBox.Show("Please Select Grn No");
                    return;
                }
                else
                {
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("PoNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                   

                    else
                    {
                        MessageBox.Show("Select Vendor Type");
                    }
                }

               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_Enter(object sender, EventArgs e)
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

        private void TxtPoNo_Leave(object sender, EventArgs e)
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

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
               
                   
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                              if (CmbVendorType.Text != ""){
                            Callsearch("PoNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                                  }
                else
                {
                    MessageBox.Show("Select Vendor Type");
                }

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }

                        e.Handled = true;
                        txtPartCode.Clear();
                    
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbVendorType.Text != "")
                    {
                        
                            Callsearch("PoNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                            FrmV.Show(this);
                            e.Handled = true;
                    }
                else
                {
                    MessageBox.Show("Select Vendor Type");
                }
                        
                   
                }
                txtPartCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            txtPartCode.Clear();
            TxtSuppName.Clear();
            TxtItemName.Clear();
            TxtItemCode.Clear();
            //TxtSuppCode.Clear();
            txtInvoiceNo.Clear();
           // TxtLocName.Clear();
            GrdPOFlx.Rows = 1;
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {

            //if (GrdPOFlx.RowSel > 0)
            //{
            //    DataTable DS = new DataTable();

            //    int Row = GrdPOFlx.RowSel;
            //    int Col = GrdPOFlx.ColSel;
            //    if (GrdPOFlx.ColSel == 8)
            //    {
            //        if (Convert.ToString(GrdPOFlx[Row, 8]) != "0.00")
            //        {
            //            if ((int)e.KeyCode == (int)Keys.Enter)
            //            {
            //                DS = BL.SupGrnSelect("FillPopup", SWOT_MFG.MdlAuto.StrAccYear, Convert.ToString(GrdPOFlx[Row, 10]), Convert.ToString(GrdPOFlx[Row, 4]), "", "", "", "");

            //                //GrdPopup.Rows = 1;
            //                if (DS.Rows.Count > 0)
            //                {
            //                    GrdPopup.Rows = 1;
            //                    GrdPopup.Cols = 4;
            //                    //GrdPOFlx.FrozenCols = 2;
            //                    GrdPopup[0, 0] = "Sl No";
            //                    GrdPopup[0, 1] = "GRN No";
            //                    GrdPopup[0, 2] = "GRN Date";
            //                    GrdPopup[0, 3] = "Quantity";

            //                    for (int i = 0; i < DS.Rows.Count; i++)
            //                    {
            //                        GrdPopup.Rows = GrdPopup.Rows + 1;
            //                        GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["GrnNo"].ToString();
            //                        GrdPopup[GrdPopup.Rows - 1, 2] = Convert.ToDateTime(DS.Rows[i]["Grndate"].ToString()).ToString("dd/MM/yyyy");
            //                        GrdPopup[GrdPopup.Rows - 1, 3] = DS.Rows[i]["ReceivedQty"].ToString();

            //                    }
            //                    SW.SWRowHeaderNocomp(GrdPopup);
            //                }
            //            }
            //            PnlPopup.BringToFront();
            //        }
            //    }
            //}
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                //if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                //{
                //    MessageBox.Show("Please Select Invoice No");
                //    return;
                //}
                ////else if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                ////{
                ////    MessageBox.Show("Please Select JobCard No");
                ////    return;
                ////}
                //else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                //{
                //    MessageBox.Show("Please Select Grn No");
                //    return;
                //}
                if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                {
                    MessageBox.Show("Please Select Invoice No");
                    return;
                }
                //else if (CmbType.Text == "Jobcard No Wise" && TxtJobCard.Text == "")
                //{
                //    MessageBox.Show("Please Select Jobcard No");
                //    return;
                //}
                else if (CmbType.Text == "GRN Wise" && TxtSuppName.Text == "")
                {
                    MessageBox.Show("Please Select Grn No");
                    return;
                }
                else
                {
                    if (CmbVendorType.Text != "")
                    {
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Vendor Type");
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")
                    {
                        MessageBox.Show("Please Select Invoice No");
                        return;
                    }
                    else
                    {
                          if (CmbVendorType.Text != ""){
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                          }
                          else
                          {
                              MessageBox.Show("Select Vendor Type");
                          }

                    }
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

        private void TxtJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {

                    if (CmbType.Text == "Invoice WIse" && txtInvoiceNo.Text == "")

                    {
                        MessageBox.Show("Please Select Invoice No");
                        return;
                    }
                    else
                    {
                        if (CmbVendorType.Text != "")
                        {
                        Callsearch("Jobcardno");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "JobcardVSGRNStatus");
                        FrmV.Show(this);
                        e.Handled = true;
                        }
                else
                {
                    MessageBox.Show("Select Vendor Type");
                }
                    }

                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            if (CmbType.Text == "Invoice WIse")
            {
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label6.Visible = false;
                GrdSummary.Clear();
                TxtSuppName.Clear();
                TxtJobCard.Clear();
                txtPartCode.Clear();


            }
            else if (CmbType.Text == "GRN Wise")
            {
                TxtJobCard.Visible = false;
                label1.Visible = false;
                LblLocCode.Visible = false;
                txtInvoiceNo.Visible = false;
                c.Visible = false;
                txtPartCode.Visible = false;

            }
            else
            {
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label6.Visible = true;
            }

        }

        private void textBox6_TextChanged(object sender, EventArgs e)
        {

        }

    }
}



            
      