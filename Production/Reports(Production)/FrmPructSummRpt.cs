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
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmPructSummRpt : Form
    {
        Blayer Bl = new Blayer();
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();

        public FrmPructSummRpt()
        {
            InitializeComponent();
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        if (cboloctype.Text == "Inhouse")
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_JobCard a,Tbl_Location  b,UserLocation c where a.LocationCode =b.LocationCode and a.LocationCode =c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "' ", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_SCPOHd a,Tbl_Location  b,UserLocation c where a.LocationCode =b.LocationCode and a.LocationCode =c.LocationCode and c.UserName='" + MdlAuto.StrUserName + "' ", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                             break;

                    case "JobCardNo":

                       
                        if (cboloctype.Text == "Inhouse")
                        {
                            if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "" && cmbFGType.Text!="") 
                            {
                                SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where    LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                                //SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where LocationType='Inhouse' and  LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != ""  && cmbFGType.Text!="")

                            {
                                SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where   LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and ItemCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                                //SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where  LocationType='Inhouse' and   LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and ItemCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "" && cmbFGType.Text != "")
                            {
                                SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where    ProductType='" + cmbFGType.Text + "' and  LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");

                                //SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where LocationType='Inhouse'   and  ProductType='"+ cmbFGType.Text +"' and  LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            //if (TxtLocationCode.Text != "" && TxtProdCode.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where LocationType='Subcontractor' and  LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtProdCode.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct JobCardNo,JobCardDate,SubAssJobCardNo  from ViwJobCard  where  LocationType='Subcontractor' and   LocationCode= '" + TxtLocationCode.Text + "' and  JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and  LocationCode= '" + TxtLocationCode.Text + "' and ItemCode= '" + TxtProdCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "JobCardNo", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "SubAssJobCardNo", "SubAss JobCardNo", "", "", "", "", "", "", "", "", "", 0, "");
                            //}

                            string str = "select distinct c.JobCardNo,c.JobCardQty from Tbl_SCPOHd a join Tbl_SCPODt b on a.PONo=b.PONo  join  Tbl_JobCardScPoDetails c on b.PONo=c.PONo and b.ItemCode=c.itemcode  where a.Accyr='" + MdlAuto.StrAccYear + "' and a.PODt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                            if (TxtLocationCode.Text != "")
                            {
                                str = str + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                            if (TxtProdCode.Text != "")
                            {
                                str = str + "and" + " " + "b.ItemCode=" + "'" + TxtProdCode.Text + "'";
                            }
                            if (txtSCCode.Text != "")
                            {
                                str = str + "and" + " " + "a.SCCode=" + "'" + txtSCCode.Text + "'";
                            }

                            if (txtPONO.Text != "")
                            {
                                str = str + "and" + " " + "a.PONo=" + "'" + txtPONO.Text + "'";
                            }

                            SW.SWComSearch(str, "JobCardNo", " C.JobCardNo", "c.JobCardQty", this, "where", "JobCard No", "JobCard Qty", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }

                        break;

                    case "Product":

                     
                        if (cboloctype.Text == "Inhouse")
                        {
                            if (TxtLocationCode.Text != "" && TxtJobCardNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != ""  && cmbFGType.Text !="")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCard a,tbl_itemhd b where a.itemcode=b.itemcode and     LocationCode= '" + TxtLocationCode.Text + "' and JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtJobCardNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "" && cmbFGType.Text != "")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.CustomerPartNo   from ViwJobCard a,tbl_itemhd b where a.itemcode=b.itemcode and  JobCardNo= '" + TxtJobCardNo.Text + "' and JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocationCode.Text != "" && TxtJobCardNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "" && cmbFGType.Text != "")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.CustomerPartNo  from ViwJobCard a,tbl_itemhd b where a.itemcode=b.itemcode and   ProductType='" + cmbFGType.Text + "' and LocationCode= '" + TxtLocationCode.Text + "' and JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        }
                        else
                        {
                            //if (TxtLocationCode.Text != "" && TxtJobCardNo.Text == "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct ItemCode,ItemName  from ViwJobCard where LocationType='Subcontractor' and   LocationCode= '" + TxtLocationCode.Text + "' and JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}
                            //else if (TxtLocationCode.Text != "" && TxtJobCardNo.Text != "" && TxtFrom.Text != "" && TxtTo.Text != "")
                            //{
                            //    SW.SWComSearch("select distinct ItemCode,ItemName   from ViwJobCard where LocationType='Subcontractor' and  JobCardNo= '" + TxtJobCardNo.Text + "' and JobCardDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)  and LocationCode= '" + TxtLocationCode.Text + "' and accyear ='" + MdlAuto.StrAccYear + "'", "Product", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            //}


                            string str1 = "select distinct b.ItemCode,b.ItemName,d.CustomerPartNo from Tbl_SCPOHd a join Tbl_SCPODt b on a.PONo=b.PONo left join  Tbl_JobCardScPoDetails c on b.PONo=c.PONo and b.ItemCode=c.itemcode join Tbl_itemhd d on b.ItemCode=d.ItemCode  where a.Accyr='" + MdlAuto.StrAccYear + "' and a.PODt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                            if (TxtLocationCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                            if (TxtJobCardNo.Text != "")
                            {
                                str1 = str1 + "and" + " " + "c.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                            }
                            if (txtSCCode.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.SCCode=" + "'" + txtSCCode.Text + "'";
                            }

                            if (txtPONO.Text != "")
                            {
                                str1 = str1 + "and" + " " + "a.PONo=" + "'" + txtPONO.Text + "'";
                            }

                            SW.SWComSearch(str1, "Product", " b.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "d.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");


                        }

                        break;
                    case "PoNo":
                          string str2 = "select distinct a.PONo,a.PODt from Tbl_SCPOHd a join Tbl_SCPODt b on a.PONo=b.PONo left join  Tbl_JobCardScPoDetails c on b.PONo=c.PONo and b.ItemCode=c.itemcode  where a.Accyr='" + MdlAuto.StrAccYear + "' and a.PODt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                            if (TxtLocationCode.Text != "")
                            {
                                str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                            }
                            if (TxtJobCardNo.Text != "")
                            {
                                str2 = str2 + "and" + " " + "c.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                            }
                            if (txtSCCode.Text != "")
                            {
                                str2 = str2 + "and" + " " + "a.SCCode=" + "'" + txtSCCode.Text + "'";
                            }

                            if (TxtProdCode.Text != "")
                            {
                                str2 = str2 + "and" + " " + "b.ItemCode=" + "'" + TxtProdCode.Text + "'";
                            }

                            SW.SWComSearch(str2, "PoNo", " a.PONo", "a.PODt", this, "where", "Po No", "Po Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                    case "SCCode":
                        string str3 = "select distinct a.SCCode,a.SCName from Tbl_SCPOHd a join Tbl_SCPODt b on a.PONo=b.PONo left join  Tbl_JobCardScPoDetails c on b.PONo=c.PONo and b.ItemCode=c.itemcode where a.Accyr='" + MdlAuto.StrAccYear + "' and a.PODt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";

                        if (TxtLocationCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtJobCardNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "c.JobCardNo=" + "'" + TxtJobCardNo.Text + "'";
                        }
                        if (txtSCCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.SCCode=" + "'" + txtSCCode.Text + "'";
                        }

                        if (TxtProdCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "b.ItemCode=" + "'" + TxtProdCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "SCCode", " a.SCCode", "a.SCName", this, "where", "Subcontractor Code", "Subcontractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;
                        
                }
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                    FrmV.Show(this);
                    e.Handled = true;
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                FrmV.Show(this);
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        break;

                    case "Product":
                        TxtProdCode.Text = FrmView.listvar;
                        TxtProdName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCardNo":
                        TxtJobCardNo.Text = FrmView.listvar;
                        break;
                    case "PoNo":
                        txtPONO.Text = FrmView.listvar;

                        break;
                    case "SCCode":
                        txtSCCode.Text = FrmView.listvar;
                        txtSCName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtProdCode.Clear();
                    TxtProdName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                TxtProdCode.Clear();
                TxtProdName.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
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
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtJobCardNo.Clear();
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back  && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                TxtJobCardNo.Clear();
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
                if (cboloctype.Text == "Inhouse" || cboloctype.Text == "Subcontractor")
                {

                    GridSc.Visible = false;
                    c1FlexGrid1.Visible = true;

                    if (TxtFrom.Text == "" || TxtTo.Text == "")
                    {
                        MessageBox.Show("From Date and To Date Should be Must", SW.strCompanyName);
                        TxtTo.Focus();
                        return;
                    }

                    if (cboloctype.Text == "")
                    {
                        MessageBox.Show("Location Type Should be Must", SW.strCompanyName);
                        cboloctype.Focus();
                        return;
                    }

                    if (comboBox1.Text == "")
                    {
                        MessageBox.Show("Report Type Should be Must", SW.strCompanyName);
                        comboBox1.Focus();
                        return;
                    }

                    if (cmbFGType.Text == "")
                    {
                        MessageBox.Show("FG / Loose Type Should Be Must", SW.strCompanyName);
                        cmbFGType.Focus();
                        return;
                    }

                    int sChkOpenFlag;
                    if (cmbFGType.Text == "")
                    {
                        cmbFGType.Text = "FG";
                    }


                    int StatusValue = 0;
                    if (ChkStatus.Checked == true)
                    {
                        StatusValue = 1;
                    }
                    c1FlexGrid1.Cols.Count = 15;
                    c1FlexGrid1.Rows.Count = 1;
                    c1FlexGrid1[0, 1] = "JobCard No";
                    c1FlexGrid1[0, 2] = "JobCard Date";
                    c1FlexGrid1[0, 3] = " SubAssembly JobCard No";
                    c1FlexGrid1[0, 4] = "Part No";
                    c1FlexGrid1[0, 5] = "Part Name";
                    c1FlexGrid1[0, 6] = "SFG Code";
                    c1FlexGrid1[0, 7] = "SFG Name";
                    c1FlexGrid1[0, 8] = "JobCard Qty";
                    c1FlexGrid1[0, 9] = "Yet To Be Prod Qty";
                    c1FlexGrid1[0, 10] = "Produced Qty";
                    c1FlexGrid1[0, 11] = "Accepted Qty";
                    c1FlexGrid1[0, 12] = "Rejected Qty";
                    c1FlexGrid1[0, 13] = "Rework Qty";
                    c1FlexGrid1[0, 14] = "Status";
                     String ss = "";
                        DataTable Dt = new DataTable();
                        DataTable Dt3 = new DataTable();
                        Dt = Bl.SelectProdSummRpt(TxtLocationCode.Text, TxtJobCardNo.Text, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "Inhouse", cmbFGType.Text, StatusValue);
                        if (Dt.Rows.Count > 0)
                        {
                            if (comboBox1.Text == "Pending")
                            {
                                for (int i = 1; i <= Dt.Rows.Count; i++)
                                {
                                    if (Convert.ToDouble(Dt.Rows[i - 1]["PndQty"]) > 0)
                                    {
                                        c1FlexGrid1.Rows.Add();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 1] = Dt.Rows[i - 1]["Jobcardno"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 2] = Convert.ToDateTime(SW.SWGet_Name("JobCardDate","Tbl_JobCard","JobCardNo",Dt.Rows[i - 1]["Jobcardno"].ToString())).ToString("dd/MM/yyyy");
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 3] = Dt.Rows[i - 1]["SubAssJobCardNo"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 4] = Dt.Rows[i - 1]["ItemCode"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 5] = Dt.Rows[i - 1]["ItemName"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 6] = Dt.Rows[i - 1]["SubItemCode"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 7] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i - 1]["SubItemCode"].ToString()); //Dt.Rows[i - 1]["RetItemName"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 8] = Dt.Rows[i - 1]["JobcardQty"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 9] = Dt.Rows[i - 1]["PndQty"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 10] = Dt.Rows[i - 1]["PrdQty"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 11] = Dt.Rows[i - 1]["AcceptQty"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 12] = Dt.Rows[i - 1]["RejectQty"].ToString();
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 13] = Dt.Rows[i - 1]["ReworkQty"].ToString();
                                        ss = SW.SWGet_Name("JCStatus", "ViwJobCard", "JobCardNo", Dt.Rows[i - 1]["Jobcardno"].ToString()); //Dt.Rows[i - 1]["RetItemName"].ToString();
                                       
                                        if (ss == "0")
                                        {
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14] = "Active";
                                        }
                                        else
                                        {
                                            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14] = "InActive";
                                        }

                                        if (Convert.ToDouble(c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 9]) > 0)
                                        {
                                            c1FlexGrid1.Rows[c1FlexGrid1.Rows.Count - 1].StyleNew.BackColor = Color.Tomato;
                                        }
                                    }
                                }
                            }
                            else if (comboBox1.Text == "Summary")
                            {

                                for (int i = 1; i <= Dt.Rows.Count; i++)
                                {
                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[i, 1] = Dt.Rows[i - 1]["Jobcardno"].ToString();
                                    c1FlexGrid1[i, 2] = Convert.ToDateTime(SW.SWGet_Name("JobCardDate", "Tbl_JobCard", "JobCardNo", Dt.Rows[i - 1]["Jobcardno"].ToString())).ToString("dd/MM/yyyy");
                                    c1FlexGrid1[i, 3] = Dt.Rows[i - 1]["SubAssJobCardNo"].ToString();
                                    c1FlexGrid1[i, 4] = Dt.Rows[i - 1]["ItemCode"].ToString();
                                    c1FlexGrid1[i, 5] = Dt.Rows[i - 1]["ItemName"].ToString();
                                    c1FlexGrid1[i, 6] = Dt.Rows[i - 1]["SubItemCode"].ToString();
                                    c1FlexGrid1[i, 7] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i - 1]["SubItemCode"].ToString());//Dt.Rows[i - 1]["RetItemName"].ToString();


                                    Dt3 = Bl.SelectProdSummRpt(Dt.Rows[i - 1]["Jobcardno"].ToString(), Dt.Rows[i - 1]["SubAssJobCardNo"].ToString(), "", "", "", "Subjobcard", "", StatusValue);

                                    if (Dt3.Rows.Count > 0)
                                    {
                                        for (int j = 1; j <= Dt3.Rows.Count; j++)
                                        {

                                            c1FlexGrid1[i, 8] = Dt3.Rows[j - 1]["JobcardQty"].ToString();
                                            c1FlexGrid1[i, 9] = Dt3.Rows[j - 1]["PndQty"].ToString();
                                            c1FlexGrid1[i, 10] = Dt3.Rows[j - 1]["PrdQty"].ToString();
                                            c1FlexGrid1[i, 11] = Dt3.Rows[j - 1]["AcceptQty"].ToString();
                                            c1FlexGrid1[i, 12] = Dt3.Rows[j - 1]["RejectQty"].ToString();
                                            c1FlexGrid1[i, 13] = Dt3.Rows[j - 1]["ReworkQty"].ToString();

                                        }
                                    }
                                    else
                                    {
                                        c1FlexGrid1[i, 8] = Dt.Rows[i - 1]["JobcardQty"].ToString();
                                        c1FlexGrid1[i, 9] = Dt.Rows[i - 1]["PndQty"].ToString();
                                        c1FlexGrid1[i, 10] = Dt.Rows[i - 1]["PrdQty"].ToString();
                                        c1FlexGrid1[i, 11] = Dt.Rows[i - 1]["AcceptQty"].ToString();
                                        c1FlexGrid1[i, 12] = Dt.Rows[i - 1]["RejectQty"].ToString();
                                        c1FlexGrid1[i, 13] = Dt.Rows[i - 1]["ReworkQty"].ToString();
                                    }

                                    ss = SW.SWGet_Name("JCStatus", "ViwJobCard", "JobCardNo", Dt.Rows[i - 1]["Jobcardno"].ToString()); //Dt.Rows[i - 1]["RetItemName"].ToString();

                                    if (ss == "0")
                                    {
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14] = "Active";
                                    }
                                    else
                                    {
                                        c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, 14] = "InActive";
                                    }
                                    if (Convert.ToDouble(c1FlexGrid1[i, 9]) > 0)
                                    {
                                        c1FlexGrid1.Rows[c1FlexGrid1.Rows.Count - 1].StyleNew.BackColor = Color.Tomato;
                                    }
                                }


                            }
                            c1FlexGrid1.Cols[1].AllowMerging = true;
                        }
                        SW.SWRowHeaderNocomp(c1FlexGrid1);
                        c1FlexGrid1.AutoSizeCols();
                   
                }
                else
                {
                    GridSc.Visible = true;
                    c1FlexGrid1.Visible = false;
                    LoadReport();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            //SW.SWCntrlsClear(this);
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtJobCardNo.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            txtPONO.Clear();
            txtSCName.Clear();
            c1FlexGrid1.Rows.Count = 1;
            //cboloctype.Text = "Inhouse";
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            //if (CmbPrint.Text == "Export To Excel")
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

        private void BtnPrint_Click(object sender, EventArgs e)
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

        private void FrmPructSummRpt_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmPructSummRpt_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar == 13)
            //    {
            //        SW.SWFormKeyPress(this, e.KeyChar);
            //    }
            //    else if (e.KeyChar == 39)
            //    {
            //        e.Handled = true;
            //    }
            //    SW.EscapeEvent(this, e);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}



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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  

        }

        private void TxtProdName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmPructSummRpt_Load(object sender, EventArgs e)
        {
            comboBox1.SelectedIndex = 0;
            cboloctype.Text = "Inhouse";
            cmbFGType.Text = "FG";
            LblF1Sc.Visible = false;
            lblF1Po.Visible = false;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            SW.AccyearValidation(TxtFrom, TxtTo, Dtp1, Dtp2);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void cboloctype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

        }

        private void comboBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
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
                 MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {

            if (SW1.ValidateLeafYear(TxtTo) == false)
            {
                SW1.CheckDate(TxtFrom, TxtTo);
            }
            else
            {
                MessageBox.Show("Invalid Date");
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }

        }

        private void cmbFGType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void LoadReport()
        {

            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();

            dt = Bl.SelectSCSummRpt(TxtLocationCode.Text, TxtJobCardNo.Text,TxtFrom.Text, TxtTo.Text,TxtProdCode.Text, "Get",txtPONO.Text, txtSCCode.Text,MdlAuto.StrAccYear);
            dtL1 = Bl.SelectSCSummRpt(TxtLocationCode.Text, "", "", "", TxtProdCode.Text, "Subcontractor2", "", "",MdlAuto.StrAccYear);

            GridSc.Cols = 17;
            GridSc.Rows = 1;
            if (dt.Rows.Count > 0)
            {
                GridSc.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GridSc.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridSc.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GridSc.Tree.Style = TreeStyleFlags.CompleteLeaf;
                GridSc.Tree.Column = 0;
                //set merging, dragging and freezing permissions
                GridSc.AllowMerging = AllowMergingEnum.RestrictCols;
                GridSc.AllowDragging = AllowDraggingEnum.Columns;
                GridSc.AllowFreezing = AllowFreezingEnum.Both;
                GridSc.AutoSizeCols();
                GridSc[0, 0] = "Subcontractor Code";
                GridSc[0, 1] = "Subcontractor Name";
                GridSc[0, 2] = "Item Code";
                GridSc[0, 3] = "Item Name";
                GridSc[0, 4] = "PO No";
                GridSc[0, 5] = "OpCode";
                GridSc[0, 6] = "Po Qty";
                GridSc[0, 7] = "JobCard Qty";
                GridSc[0, 8] = "ScDC No";
                GridSc[0, 9] = "ScGrn No";
                GridSc[0, 10] = "IssueItem Code";
                GridSc[0, 11] = "IssueItem Name";
                GridSc[0, 12] = "DC Qty";
                GridSc[0, 13] = "GRN Qty";
                GridSc[0, 14] = "Produced Qty";
                GridSc[0, 15] = "Pnd Qty";
    


                System.Globalization.CultureInfo language = new System.Globalization.CultureInfo("hi-IN");
                InputLanguage.CurrentInputLanguage = InputLanguage.FromCulture(language);
                // Set the Format of the respective Column to Currency
                GridSc.AllowDragging = AllowDraggingEnum.Columns;


                GridSc.OutlineCol = 0;
                GridSc.set_ColWidth(0, 150);
                GridSc.set_ColWidth(1, 200);
                GridSc.set_ColWidth(2, 150);
                GridSc.set_ColWidth(3, 250);
                GridSc.set_ColWidth(4, 150);
                GridSc.set_ColWidth(5, 150);
                GridSc.set_ColWidth(6, 150);
                GridSc.set_ColWidth(7, 150);
                GridSc.set_ColWidth(8, 150);
                GridSc.set_ColWidth(9, 150);
                GridSc.set_ColWidth(10, 150);
                GridSc.set_ColWidth(11, 150);
                GridSc.set_ColWidth(12, 150);
                GridSc.set_ColWidth(13, 150);
                GridSc.set_ColWidth(14, 150);
                GridSc.set_ColWidth(15, 150);
                GridSc.set_ColWidth(16, 150);

                //*** Level One ***//
                int j = 0;
                Double Value = 0.00, Value1 = 0.00, Value2 = 0.00,value3=0.00 ;
                for (int i = 0; i < dt.Rows.Count; i++)
                {

                    GridSc.Rows = GridSc.Rows + 1;
                    GridSc.set_IsSubtotal(GridSc.Rows - 1, true);
                    GridSc.set_RowOutlineLevel(GridSc.Rows - 1, 0);
                    GridSc[GridSc.Rows - 1,0] = dt.Rows[i]["SCCode"].ToString();
                    GridSc[GridSc.Rows - 1, 1] = dt.Rows[i]["SCName"].ToString();
                    GridSc[GridSc.Rows - 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    GridSc[GridSc.Rows - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    GridSc[GridSc.Rows - 1,4] = dt.Rows[i]["PONo"].ToString();
                    dtL2 = Bl.SelectSCSummRpt("", "", "", "", "", "Subcontractor3",dt.Rows[i]["PONo"].ToString(),"", MdlAuto.StrAccYear);
                     GridSc[GridSc.Rows - 1,5] = dt.Rows[i]["opcode"].ToString();
                     GridSc[GridSc.Rows - 1, 6] = dt.Rows[i]["Qty"].ToString(); 
                     GridSc[GridSc.Rows - 1, 7] = dt.Rows[i]["JobCardQty"].ToString();
                    if (dtL2.Rows.Count > 0)
                    {
                        GridSc[GridSc.Rows - 1, 14] = dtL2.Rows[0]["ProducedQty"].ToString();
                    }
                    else
                    {
                        GridSc[GridSc.Rows - 1, 14] = "0.00";
                    }
                    Value=Convert.ToDouble( dt.Rows[i]["Qty"].ToString());
                    Value1=Convert.ToDouble( dt.Rows[i]["JobCardQty"].ToString());
                    Value2=Convert.ToDouble( dtL2.Rows[0]["ProducedQty"].ToString());
                    value3 = Value1 + Value2;
                    //if (value3 > Value)
                    //{
                    //    GridSc[GridSc.Rows - 1, 15] = "0.00";
                    //}
                    //else
                    //{
                        GridSc[GridSc.Rows - 1, 15] = Value - value3;
                    //}
                  
                    GridSc.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridSc.Rows - 1, 0, GridSc.Rows - 1, GridSc.Cols - 1, true);
                    GridSc.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridSc.Rows - 1, 0, GridSc.Rows - 1, GridSc.Cols - 1, Color.LightCoral);
                    GridSc.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridSc.Rows - 1, 0, GridSc.Rows - 1, GridSc.Cols - 1, Color.Black);
                   
                    if (dtL1.Rows.Count > 0)
                    {

                        for (int k = 0; k < dtL1.Rows.Count; k++)
                        {
                            if (dt.Rows[i]["PONo"].ToString() == dtL1.Rows[k]["SubContPoNo"].ToString())
                            {
                                GridSc.Rows = GridSc.Rows + 1;
                                GridSc.set_IsSubtotal(GridSc.Rows - 1, false);
                                GridSc[GridSc.Rows - 1, 8] = dtL1.Rows[k]["DesMemoNo"].ToString();
                                GridSc[GridSc.Rows - 1, 9] = dtL1.Rows[k]["SCGrnNo"].ToString();
                                GridSc[GridSc.Rows - 1, 10] = dtL1.Rows[k]["IssueItemCode"].ToString();
                                GridSc[GridSc.Rows - 1, 11] = dtL1.Rows[k]["IssueItemName"].ToString();
                                GridSc[GridSc.Rows - 1, 12] = dtL1.Rows[k]["DCQty"].ToString();
                                GridSc[GridSc.Rows - 1, 13] = dtL1.Rows[k]["GRNQty"].ToString();                              

                            }
                            GridSc.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontItalic, GridSc.Rows - 1, 0, GridSc.Rows - 1, GridSc.Cols - 1, true);
                            GridSc.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GridSc.Rows - 1, 0, GridSc.Rows - 1, GridSc.Cols - 1, Color.DarkBlue);
                            //GrdGrnSumm.set_IsCollapsed(GrdGrnSumm.Rows - 1, true);
                        }

                    }
                   
                   // GridSc[GridSc.Rows - 1, 15] = Convert.ToString(Convert.ToDouble(dt.Rows[i]["Qty"].ToString()) - Convert.ToDouble(dt.Rows[i]["JobCardQty"].ToString()) - Convert.ToDouble(dtL2.Rows[0]["ProducedQty"].ToString()));
                }
                j++;

            }
        }

        private void txtPONO_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("PoNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPONO_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("PoNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPONO_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("PoNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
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

        private void txtPONO_Enter(object sender, EventArgs e)
        {
            lblF1Po.Visible = true;
        }

        private void txtPONO_Leave(object sender, EventArgs e)
        {
            lblF1Po.Visible = false;
        }

        private void txtSCName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("SCCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSCName_Enter(object sender, EventArgs e)
        {
            LblF1Sc.Visible = true;
        }

        private void txtSCName_Leave(object sender, EventArgs e)
        {
            LblF1Sc.Visible = false;
        }

        private void txtSCName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("SCCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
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

        private void txtSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("SCCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProdSummRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void cboloctype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cboloctype.Text == "Inhouse")
            {
                c1FlexGrid1.Visible = true;
                GridSc.Visible = false;
                txtPONO.Visible = false;
                lblpo.Visible = false;
                txtSCCode.Visible = false;
                txtSCName.Visible = false;
                lblSc.Visible = false;

                ChkStatus.Visible = true;
                cmbFGType.Visible = true;
                lblFg.Visible = true;
                comboBox1.SelectedIndex = 0;
                comboBox1.Enabled = true;
            }
            else
            {
                c1FlexGrid1.Visible = false;
                GridSc.Visible = true;
                txtPONO.Visible = true;
                lblpo.Visible = true;
                txtSCCode.Visible = true;
                txtSCName.Visible = true;
                lblSc.Visible = true;

                ChkStatus.Visible = false;
                cmbFGType.Visible = false;
                lblFg.Visible = false;
                comboBox1.SelectedIndex = 0;
                comboBox1.Enabled = false;
            }
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            if (Dtp1.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void Dtp1_Validated(object sender, EventArgs e)
        {
            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            {
                TxtFrom.Text = "";
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            }
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            if (Dtp2.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void Dtp2_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void cmbFGType_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void ChkStatus_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void GridSc_KeyDown(object sender, KeyEventArgs e)
        {

            //if (GridSc.RowSel > 0)
            //{
              
            //}
        }

        private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
        {
            if (c1FlexGrid1.RowSel > 0)
            {
                if ((int)e.KeyCode == (int)Keys.Enter)
                {
                    int Row = c1FlexGrid1.RowSel;
                    if (c1FlexGrid1.Cols.Count > 12)
                    {
                        string data = Convert.ToString(c1FlexGrid1[Row, 3]);
                        if (Convert.ToString(c1FlexGrid1[c1FlexGrid1.RowSel, 14]) == "Active")
                        {
                            c1FlexGrid1.Cols.Count = 12;
                            c1FlexGrid1.Rows.Count = 1;
                            c1FlexGrid1[0, 1] = "JobCard No";
                            c1FlexGrid1[0, 2] = "Item Code";
                            c1FlexGrid1[0, 3] = "Item Name";
                            c1FlexGrid1[0, 4] = "Operation Name";
                            c1FlexGrid1[0, 5] = "Location";
                            c1FlexGrid1[0, 6] = "Production Qty";
                            c1FlexGrid1[0, 7] = "Produce Qty";
                            c1FlexGrid1[0, 8] = "Yet To Produce";
                            c1FlexGrid1[0, 9] = "Accept Qty";
                            c1FlexGrid1[0, 10] = "Rework Qty";
                            c1FlexGrid1[0, 11] = "Reject Qty";
                            DataTable Dt = new DataTable();
                            Dt = Bl.SelectProdSummRpt(TxtLocationCode.Text, data, TxtFrom.Text, TxtTo.Text, TxtProdCode.Text, "InnerSummary", cmbFGType.Text, 0);
                            if (Dt.Rows.Count > 0)
                            {
                                for (int i = 1; i <= Dt.Rows.Count; i++)
                                {
                                    c1FlexGrid1.Rows.Add();
                                    c1FlexGrid1[i, 1] = Dt.Rows[i - 1]["SubAssJobCardNo"].ToString();
                                    c1FlexGrid1[i, 2] = Dt.Rows[i - 1]["RetItemCode"].ToString();
                                    c1FlexGrid1[i, 3] = Dt.Rows[i - 1]["RetItemName"].ToString();
                                    c1FlexGrid1[i, 4] = Dt.Rows[i - 1]["OperationName"].ToString();
                                    c1FlexGrid1[i, 5] = Dt.Rows[i - 1]["Location"].ToString();
                                    c1FlexGrid1[i, 6] = Dt.Rows[i - 1]["ProductionQty"].ToString();
                                    c1FlexGrid1[i, 7] = Dt.Rows[i - 1]["ProduceQty"].ToString();
                                    c1FlexGrid1[i, 8] = Dt.Rows[i - 1]["YetToProduce"].ToString();
                                    c1FlexGrid1[i, 9] = Dt.Rows[i - 1]["AcceptQty"].ToString();
                                    c1FlexGrid1[i, 10] = Dt.Rows[i - 1]["ReworkQty"].ToString();
                                    c1FlexGrid1[i, 11] = Dt.Rows[i - 1]["RejectQty"].ToString();
                                }
                                c1FlexGrid1.AutoSizeCols();
                            }

                        }
                    }
                    else if ((int)e.KeyCode == (int)Keys.Back)
                    {
                        BtnProcess_Click("", e);
                       
                    }
                }
                else if ((int)e.KeyCode == (int)Keys.Back)
                {
                    BtnProcess_Click("", e);
                 
                }
            }
            if (c1FlexGrid1.RowSel > 0)
            {
                DataTable DS = new DataTable();
                int Row1 = c1FlexGrid1.RowSel;
                int Col = c1FlexGrid1.ColSel;
                if (c1FlexGrid1.ColSel == 7)
                {
                    if (Convert.ToString(c1FlexGrid1[c1FlexGrid1.Row, 7]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            GrdPopup.Rows = 0;
                            GrdPopup.Rows = 1;
                            GrdPopup.Cols = 3;

                            GrdPopup[0, 0] = "Sl No";
                            GrdPopup[0, 1] = "Bar Code";
                            GrdPopup[0, 2] = "Quantity";

                            DS = Bl.SelectProdSummRpt(TxtLocationCode.Text, Convert.ToString(c1FlexGrid1[c1FlexGrid1.Row, 1]), TxtFrom.Text, TxtTo.Text, Convert.ToString(c1FlexGrid1[c1FlexGrid1.Row, 2]), "BinNo", "", 0);                            
                            if (DS.Rows.Count > 0)
                            {
                                for (int i = 0; i < DS.Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1;                                  
                                    GrdPopup[GrdPopup.Rows - 1, 1] = DS.Rows[i]["BarCode"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = DS.Rows[i]["Quantity"].ToString();//Convert.ToDateTime(DS.Rows[i]["ItemCode"].ToString()).ToString("dd/MM/yyyy");
                               
                                }
                                SW.SWRowHeaderNocomp(GrdPopup);
                            }
                        }
                        PnlPopup.BringToFront();
                    }
                }
            }
           // }
        }

        private void c1FlexGrid1_OwnerDrawCell(object sender, OwnerDrawCellEventArgs e)
        {

        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }
    }
}
