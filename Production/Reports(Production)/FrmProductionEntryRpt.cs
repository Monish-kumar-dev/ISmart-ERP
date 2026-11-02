//using System;
//using System.Collections.Generic;
//using System.ComponentModel;
//using System.Data;
//using System.Drawing;
//using System.Linq;
//using System.Text;
//using System.Data.SqlClient;
//using System.Windows.Forms;
//using System.Data.OleDb;
//using C1.Win.C1FlexGrid;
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
    public partial class FrmProductionEntryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

        String ProdNo, JobcardNo, ItemCode = "";

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private iTextSharp.text.Rectangle pageSize;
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
        public FrmProductionEntryRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }


        private void FrmProductionEntryRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(GrdProdEntry);
                GrdProdEntry.Rows.Count = 1;
                CmbExport.Text = "Excel";
                GrdProdEntry.Rows.Count = 1;
                TxtSLocationCode.Focus();
                Emt();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                //if (TxtSLocationCode.Text == "")
                //{
                //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtSLocationCode, TxtSLocationCode);
                //}
                //TxtSLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "MainLoc", "1");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            
        }

        private void FrmProductionEntryRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                //e.Cancel = true;
                //SW.SWCallSave(this, "EXIT");
                //SW.SWFormButtonStatus(this, "Exit");
                e.Cancel = true;
                DialogResult result;
                result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    this.Hide();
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
                switch (_strOpt)
                {
                    case "JobCardNo":
                        //if (TxtSLocationCode.Text != "" && TxtSPartNo.Text == "" && TxtSEmployee.Text == ""&& TxtSRetItemCode.Text =="")
                        //{
                        //    SW.SWComSearch(" Select DISTINCT a.JobCardNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntOp d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and b.LocationCode='" + TxtSLocationCode.Text + "'and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "", this, "Where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtSLocationCode.Text != "" && TxtSPartNo.Text != "" && TxtSEmployee.Text== "" && TxtSRetItemCode.Text=="")
                        //{
                        //    SW.SWComSearch(" Select DISTINCT a.JobCardNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntOp d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and b.LocationCode='" + TxtSLocationCode.Text + "' and a.PartNo='" + TxtSPartNo.Text + "'c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "", this, "Where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtSLocationCode.Text != "" && TxtSPartNo.Text == "" && TxtSEmployee.Text != "" && TxtSRetItemCode.Text=="")
                        //{
                        //    SW.SWComSearch("Select DISTINCT a.JobCardNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntOp d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and b.LocationCode='" + TxtSLocationCode.Text + "' and d.EmployeeName='" + TxtSEmployee.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "", this, "Where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (TxtSLocationCode.Text != "" && TxtSPartNo.Text == "" && TxtSEmployee.Text == "" && TxtSRetItemCode.Text != "")
                        //{
                        //    SW.SWComSearch("Select DISTINCT a.JobCardNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntOp d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and b.LocationCode='" + TxtSLocationCode.Text + "' and a.RetItemCode='" + TxtSRetItemCode.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "", this, "Where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

                        //else if (TxtSLocationCode.Text != "" && TxtSPartNo.Text != "" && TxtSEmployee.Text != "" && TxtSRetItemCode.Text != "")
                        //{
                        //    SW.SWComSearch(" Select DISTINCT a.JobCardNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntOp d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and b.LocationCode='" + TxtSLocationCode.Text + "' and a.PartNo='" + TxtSPartNo.Text + "' and d.EmployeeName='" + TxtSEmployee.Text + "'and a.RetItemCode='" + TxtSRetItemCode.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "JobCardNo", "a.JobCardNo", "", this, "Where", "JobCard No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //break;
                        //if (TxtSLocationCode.Text != "")
                        //{
                        string str1 = " Select DISTINCT a.JobCardNo,a.PartNo,a.PartName  from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103) ";
                           
                          if (TxtSEmployee.Text != "")
                          {
                              str1 = str1 + "and" + " " + "a.OperatorName=" + "'" + TxtSEmployee.Text + "'";
                          } 
                          if (TxtSRetItemCode.Text!="")
                            {
                                str1 = str1 + "and" + " " + "a.RetItemCode=" + "'" + TxtSRetItemCode.Text + "'";
                            }
                          if (TxtSPartNo.Text!="")
                            {
                                str1 = str1 + "and" + " " + "a.PartNo=" + "'" + TxtSPartNo.Text + "'";
                            }
                          if (TxtSLocationCode.Text != "")
                          {
                              str1 = str1 + "and" + " " + "b.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                          }
                          SW.SWComSearch(str1, "JobCardNo", "a.JobCardNo", "a.PartNo", this, "where", "JobCard No", "Part No", "Desc", "a.PartName", "Part Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        break;

                    case "Part":
                        if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSEmployee.Text == "" && TxtSRetItemCode.Text=="")
                        {
                            SW.SWComSearch("Select DISTINCT a.PartNo,a.PartName,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode and b.LocationCode=c.LocationCode  and b.LocationCode='" + TxtSLocationCode.Text + "'and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Part", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text != "" && TxtSEmployee.Text == "" &&TxtSRetItemCode.Text=="")
                        {
                            SW.SWComSearch("Select DISTINCT a.PartNo,a.PartName,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "'and a.JobCardNo='" + TxtSJobCardNo.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Part", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSEmployee.Text != "" && TxtSRetItemCode.Text=="")
                        {
                            SW.SWComSearch("Select DISTINCT a.PartNo,a.PartName,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "'and a.OperatorName='" + TxtSEmployee.Text + "'  and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Part", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSEmployee.Text == "" && TxtSRetItemCode.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.PartNo,a.PartName,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode  and b.LocationCode=c.LocationCode  and b.LocationCode='" + TxtSLocationCode.Text + "'and a.OperatorName='" + TxtSEmployee.Text + "' and a.RetItemCode='" + TxtSRetItemCode.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Part", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text != "" && TxtSEmployee.Text != "" && TxtSRetItemCode.Text!="")
                        {
                            SW.SWComSearch("Select DISTINCT a.PartNo,a.PartName,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "'and a.JobCardNo='" + TxtSJobCardNo.Text + "'and a.OperatorName='" + TxtSEmployee.Text + "'and a.RetItemCode='" + TxtSRetItemCode.Text + "'and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Part", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSEmployee.Text != "" && TxtSRetItemCode.Text != "")
                        {
                            SW.SWComSearch("Select DISTINCT a.PartNo,a.PartName,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "'and a.OperatorName='" + TxtSEmployee.Text + "'and a.RetItemCode='" + TxtSRetItemCode.Text + "'and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Part", "a.PartNo", "a.PartName", this, "where", "Item Code", "Item Name", "Desc", "d.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                             break;
                        //if(TxtSLocationCode.Text!="")
                        //{
                           
                        //   string str2="Select DISTINCT a.PartNo,a.PartName from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntOp d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)";
                        //   if (TxtSEmployee.Text != "")
                        //   {
                        //       str2 = str2 + "and" + " " + "d.EmployeeName=" + "'" + TxtSEmployee.Text + "'";
                        //   }
                        //   if (TxtSRetItemCode.Text != "")
                        //   {
                        //       str2 = str2 + "and" + " " + "a.RetItemCode=" + "'" + TxtSRetItemCode.Text + "'";
                        //   }
                        //   if (TxtSJobCardNo.Text != "")
                        //   {
                        //       str2 = str2 + "and" + " " + "a.JobCardNo=" + "'" + TxtSJobCardNo.Text + "'";
                        //   }
                        //   if (TxtSLocationCode.Text != "")
                        //   {
                        //       str2 = str2 + "and" + " " + "b.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        //   }
                        //   SW.SWComSearch(str2, "Part", "a.PartNo", "a.PartName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        ////}
                      
                        //break;
                    case "Employee":
                        if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSPartNo.Text == "" && TxtSRetItemCode.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.OperatorName from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode  and b.LocationCode='" + TxtSLocationCode.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Employee", "a.OperatorName", "", this, "where", "Operator Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text != "" && TxtSPartNo.Text == "" && TxtSRetItemCode.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.OperatorName  from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "' and a.JobCardNo='" + TxtSJobCardNo.Text + "'and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Employee", "a.OperatorName", "", this, "where", "Operator Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSPartNo.Text != "" && TxtSRetItemCode.Text == "")
                        {
                            SW.SWComSearch("select DISTINCT a.OperatorName  from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode  and b.LocationCode='" + TxtSLocationCode.Text + "' and a.PartNo='" + TxtSPartNo.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Employee", "a.OperatorName", "", this, "where", "Operator Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text == "" && TxtSPartNo.Text == "" && TxtSRetItemCode.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.OperatorName  from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "' and a.PartNo='" + TxtSPartNo.Text + "'and a.RetItemCode='" + TxtSRetItemCode.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Employee", "a.OperatorName", "", this, "where", "Operator Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text != "" && TxtSPartNo.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.OperatorName  from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode  and b.LocationCode='" + TxtSLocationCode.Text + "' and a.JobCardNo='" + TxtSJobCardNo.Text + "' and a.PartNo='" + TxtSPartNo.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Employee", "a.OperatorName", "", this, "where", "Operator Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (TxtSLocationCode.Text != "" && TxtSJobCardNo.Text != "" && TxtSPartNo.Text == "" && TxtSRetItemCode.Text != "")
                        {
                            SW.SWComSearch("select DISTINCT a.OperatorName from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and b.LocationCode='" + TxtSLocationCode.Text + "' and a.JobCardNo='" + TxtSJobCardNo.Text + "' and a.RetItemCode='" + TxtSRetItemCode.Text + "' and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)", "Employee", "a.OperatorName", "", this, "where", "Operator Name", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        //if (TxtSLocationCode.Text != "")
                        //{
                        //string str3 = "select DISTINCT d.ProductionNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_PrdEntBar d where a.ProductionNo=c.ProductionNo and b.LocationCode=c.LocationCode and c.ProductionNo=d.ProductionNo and a.MachineCode=d.MachineCode and a.JobCardNo=d.JobCardNo and a.RetItemCode=d.RetItemCode and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)";

                        //   if (TxtSPartNo.Text != "")
                        //   {
                        //       str3 = str3 + "and" + " " + "a.PartNo=" + "'" + TxtSPartNo.Text + "'";   
                        //   }
                        //   if (TxtSRetItemCode.Text != "")
                        //   {
                        //       str3 = str3 + "and" + " " + "a.RetItemCode=" + "'" + TxtSRetItemCode.Text + "'";
                        //   }
                        //   if (TxtSJobCardNo.Text != "")
                        //   {
                        //       str3 = str3 + "and" + " " + "a.JobCardNo=" + "'" + TxtSJobCardNo.Text + "'";
                        //   }
                        //   if (TxtSLocationCode.Text != "")
                        //   {
                        //       str3 = str3 + "and" + " " + "b.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                        //   }
                        //   SW.SWComSearch(str3, "Employee", "d.ProductionNo", "", this, "where", "Production No", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        ////}

                        break;
                    case "ReturnItemCode":
                        //if (TxtSLocationCode.Text != "")
                        //{
                        string str4 = "select DISTINCT a.RetItemCode,a.RetItemName ,d.CustomerPartNo from Tbl_PrdEntJob a,Tbl_Location b,Tbl_PrdEntHd c,Tbl_itemhd d where a.ProductionNo=c.ProductionNo and a.PartNo=d.ItemCode and b.LocationCode=c.LocationCode  and c.ProductionDate between convert(datetime, '" + (TxtFrom.Text) + "',103) and convert(datetime,'" + (TxtTo.Text) + "',103)";

                            if (TxtSPartNo.Text != "")
                            {
                                str4 = str4 + "and" + " " + "a.PartNo=" + "'" + TxtSPartNo.Text + "'";
                            }
                            if (TxtSEmployee.Text != "")
                            {
                                str4 = str4 + "and" + " " + "a.OperatorName=" + "'" + TxtSEmployee.Text + "'";
                            }
                            if (TxtSJobCardNo.Text != "")
                            {
                                str4 = str4 + "and" + " " + "a.JobCardNo=" + "'" + TxtSJobCardNo.Text + "'";
                            }
                            if (TxtSLocationCode.Text != "")
                            {
                                str4 = str4 + "and" + " " + "b.LocationCode=" + "'" + TxtSLocationCode.Text + "'";
                            }
                            SW.SWComSearch(str4, "ReturnItemCode", "a.RetItemCode", "a.RetItemName", this, "where", "Return ItemCode", "Return ItemName", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}

                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "JobCardNo":
                        TxtSJobCardNo.Text = FrmView.listvar;
                        break;

                    case "Part":
                      //  TxtItemName.Text = FrmView.ListSubVar;
                        TxtSPartNo.Text = FrmView.listvar;
                        break;


                    case "Location":
                        TxtSLocationCode.Text = FrmView.listvar;
                      //  TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Employee":
                        TxtSEmployee.Text = FrmView.listvar;
                        break;
                    case "ReturnItemCode":
                        TxtSRetItemCode.Text = FrmView.listvar;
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


        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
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

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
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

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Leave(object sender, EventArgs e)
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

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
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

        private void TxtSJobCardNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_Enter(object sender, EventArgs e)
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

        private void TxtSEmployee_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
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

        private void TxtSEmployee_Leave(object sender, EventArgs e)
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

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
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

        private void TxtSPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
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

        private void button2_Click(object sender, EventArgs e)
        {
            if (CmbExport.Text == "Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {

                    GrdProdEntry.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);

                }
            }
           
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSJobCardNo.Clear();
            TxtSEmployee.Clear();
            TxtSPartNo.Clear();
            TxtSLocationCode.Clear();
            TxtSRetItemCode.Clear();
            progressBar1.Visible = false;
           
            GrdProdEntry.Rows.Count = 1;
            CmbExport.Text = "Excel";
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }
            if (TxtSLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtSLocationCode, TxtSLocationCode);
            }
           // filter();            
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emt();
            LoadReport(TxtSLocationCode.Text);
            //filter();
        }

        public void LoadReport(string LocationCode)
        {
            try
            {
                GrdProdEntry.Cols.Count= 17;
                GrdProdEntry.Rows.Count= 1;
                DataTable dt = new DataTable();           
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //    return;
                //}
                //if (TxtSLocationCode.Text != "")
                //{

                    progressBar1.Value = 1;
                    progressBar1.Maximum = 100;
                    //progressBar1.Visible = true;
                    progressBar1.PerformStep();
                   // GrdProdEntry.AllowMerging = AllowMergingEnum.Free;
                      GrdProdEntry.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Custom;
                    progressBar1.Value = 16;
                    progressBar1.CreateGraphics().DrawString(16 + "%", new Font("Bodoni MT", (float)10, FontStyle.Regular), Brushes.Black, new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
                    dt = BL.SelectProEntry(TxtSLocationCode.Text, TxtSJobCardNo.Text, TxtSPartNo.Text, TxtSEmployee.Text,TxtSRetItemCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "BtnProcess");
                    if (dt.Rows.Count > 0)
                    {
                        GrdProdEntry[0, 0] = "Sl No";                       
                        GrdProdEntry[0, 1] = "Production No";
                        GrdProdEntry[0, 2] = "Production Date";
                        GrdProdEntry[0, 3] = "JobCard No";
                        GrdProdEntry[0, 4] = "JobCard Date";
                        GrdProdEntry[0, 5] = "Customer Part No";
                        GrdProdEntry[0, 6] = "Part No";
                        GrdProdEntry[0, 7] = "Part Name";
                        GrdProdEntry[0, 8] = "Return Item Code";
                        GrdProdEntry[0, 9] = "Return Item Name";
                        GrdProdEntry[0, 10] = "Start Time";
                        GrdProdEntry[0, 11] = "End Time";
                        GrdProdEntry[0, 12] = "Production Qty";
                        GrdProdEntry[0, 13] = "Accept Qty";
                        GrdProdEntry[0, 14] = "Rejected Qty";
                        GrdProdEntry[0, 15] = "Machine Name";
                        GrdProdEntry[0, 16] = "Operator Name";                        
                        progressBar1.Maximum = dt.Rows.Count;
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdProdEntry.Rows.Add();

                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 1] = dt.Rows[i - 1]["ProductionNo"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 2] = Convert.ToDateTime(dt.Rows[i - 1]["ProductionDate"]).ToString("dd/MM/yyyy");
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 3] = dt.Rows[i - 1]["JobCardNo"].ToString();
                            String date = SW.SWGet_Name("JobCardDate", "Tbl_JobCard", "JobCardNo", dt.Rows[i - 1]["JobCardNo"].ToString());
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 4] = Convert.ToDateTime(date);
                            // Convert.ToDateTime(dt.Rows[i - 1]["JobCardDate"]).ToString("dd/MM/yyyy");
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 5] = dt.Rows[i - 1]["CustomerPartNo"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 6] = dt.Rows[i - 1]["PartNo"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 7] = dt.Rows[i - 1]["PartName"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 8] = dt.Rows[i - 1]["RetItemCode"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 9] = dt.Rows[i - 1]["RetItemName"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 10] = dt.Rows[i - 1]["StartTime"];
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 11] = dt.Rows[i - 1]["EndTime"];
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 12] = dt.Rows[i - 1]["PrdQty"];
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 13] = dt.Rows[i - 1]["AcceptQty"];
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 14] = dt.Rows[i - 1]["RejectQty"];
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 15] = dt.Rows[i - 1]["MachineName"];

                            DataTable dtM = BL.SelectProEntry(dt.Rows[i - 1]["ProductionNo"].ToString(), dt.Rows[i - 1]["JobCardNo"].ToString(), dt.Rows[i - 1]["PartNo"].ToString(), TxtSEmployee.Text, dt.Rows[i - 1]["RetItemCode"].ToString(), dt.Rows[i - 1]["RowNo"].ToString(), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "Operator");

                            if (dtM.Rows.Count > 0)
                            {
                                for (int M = 0; M <= dtM.Rows.Count-1; M++)
                                {
                                    if (M != 0)
                                    {
                                        GrdProdEntry.Rows.Add();
                                    }
                                    GrdProdEntry[GrdProdEntry.Rows.Count - 1, 16] = dtM.Rows[M]["OperatorName"].ToString();
                                }
                            }

                            progressBar1.Value = i;
                        }
                        
                        dt1 = BL.SelectProEntry(TxtSLocationCode.Text, TxtSJobCardNo.Text, TxtSPartNo.Text, TxtSEmployee.Text, TxtSRetItemCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "BtnProcessTotal");

                      
                    if (dt1.Rows.Count > 0)
                    {
                        GrdProdEntry.Rows.Add();
                        GrdProdEntry[GrdProdEntry.Rows.Count-1, 12] = dt1.Rows[0]["PrdQty"];
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 13] = dt1.Rows[0]["AcceptQty"];
                    }
                    for (int c = 1; c < GrdProdEntry.Rows.Count-1; c++)
                    {
                        GrdProdEntry.Rows[c].AllowMerging = true;
                        GrdProdEntry.Cols[11].AllowMerging = true;
                        GrdProdEntry.Cols[12].AllowMerging = true;
                    }
                    //GrdProdEntry.Cols[12].AllowMerging = true;

                        //GrdProdEntry.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        //GrdProdEntry.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Accept Qty");
                        //GrdProdEntry.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Production Qty");                                          
                        GrdProdEntry.AutoSizeCols();
                        //GrdProdEntry.Cols[11].AllowMerging = true;

                        //GrdProdEntry.Cols[12].AllowMerging = true;
                        SW.SWRowHeaderNocomp(GrdProdEntry);
                        progressBar1.Visible = false;
                    }
                   
                //}
                
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        private void Emt()
        {
            if (TxtSEmployee.Text == "Press F1 For Choose")
            {
                TxtSEmployee.Text = "";
            }
            if (TxtSLocationCode.Text == "Press F1 For Choose")
            {
                TxtSLocationCode.Text = "";
            }
            if (TxtSJobCardNo.Text == "Press F1 For Choose")
            {
                TxtSJobCardNo.Text = "";
            }
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
        }

        private void progressBar1_Click(object sender, EventArgs e)
        {

        }

        private void GrdProdEntry_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdProdEntry);
        }

        private void CmbExport_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdProdEntry.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdProdEntry.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void FrmProductionEntryRpt_FormClosed(object sender, FormClosedEventArgs e)
        {

        }

        private void TxtSRetItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    Callsearch("ReturnItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRetItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                //else
                //{
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ReturnItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //}

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReturnItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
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

        private void TxtSRetItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProdEntry_KeyDown(object sender, KeyEventArgs e)
        {
            GrdPrdRej.BringToFront();
            GrdPrdRej.Visible = true;
            if (GrdProdEntry.RowSel > 0)
            {

                int selectedRow = GrdProdEntry.Row;
                int LastRow = GrdProdEntry.Rows.Count - 1;
                if (e.KeyCode == Keys.Enter)
                {
                    if (LastRow != selectedRow)
                    {
                        ProdNo = Convert.ToString(GrdProdEntry[selectedRow, 1]);
                        JobcardNo = Convert.ToString(GrdProdEntry[selectedRow, 3]);
                        ItemCode = Convert.ToString(GrdProdEntry[selectedRow, 5]);
                    }
                    Process1(ProdNo,JobcardNo, ItemCode);
                }

            }
        }

        private void Process1(String ProdNo, String JobcardNo, String ItemCode)
        {
            GrdPrdRej.DataSource = null;
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectProEntry(ProdNo, JobcardNo, ItemCode, "", "", Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), "ProdRej");

            if (dt1.Rows.Count > 0)
            {
                GrdPrdRej.DataSource = dt1;
                SW.SWRowHeaderNoComp(GrdPrdRej);
            }
        }

        private void GrdPrdRej_KeyDown(object sender, KeyEventArgs e)
        {
            GrdPrdRej.SendToBack();
            GrdPrdRej.Visible = false;
        }

    }
}
