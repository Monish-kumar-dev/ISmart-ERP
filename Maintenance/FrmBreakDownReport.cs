using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Data.SqlClient;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmBreakDownReport : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        DataTable DtData = new DataTable();
        DataTable DtData6 = new DataTable();

        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate6 = new DataTable();

        DataRow DRow = null;
        DataRow DRow6 = null;
        public FrmBreakDownReport()
        {
            InitializeComponent();
        }

        private void FrmBreakDownReport_Load(object sender, EventArgs e)
        {
            txtfromdt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txttodt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txttodt.Text).ToString("MM/dd/yyyy")) == false)
            {
                txttodt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }

            cmbtype.Text = "Pending";

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable DtDatas1 = new DataTable();
            DataTable DtDatas2 = new DataTable();
            //if (SW.ValidateForm(this))
            //{


            if (cmbtype.Text == "")
            {
                cmbtype.Text = "Pending"; 
            }

            if (cmbtype.Text != "")
            {

                if (cmbtype.Text == "Pending")
                {
                    DtDatas1 = BL.BreakDownReport("",txtmachineId.Text, txtEntryNo.Text,txtpriority.Text,txtProblem.Text,txtfromdt.Text, txttodt.Text,"", "Pending");
                }

                else if (cmbtype.Text == "Waiting For Acknowledge")
                {
                    DtDatas1 = BL.BreakDownReport("", txtmachineId.Text, txtEntryNo.Text, txtpriority.Text, txtProblem.Text, txtfromdt.Text, txttodt.Text, "", "Ack");
                }
                else if (cmbtype.Text == "Completed")
                {
                    DtDatas1 = BL.BreakDownReport("", txtmachineId.Text, txtEntryNo.Text, txtpriority.Text, txtProblem.Text, txtfromdt.Text, txttodt.Text, "", "Completed");
                }
                else if (cmbtype.Text == "Summary")
                {
                    DtDatas1 = BL.BreakDownReport("", txtmachineId.Text, txtEntryNo.Text, txtpriority.Text, txtProblem.Text, txtfromdt.Text, txttodt.Text, "", "Summary");
                }                
                if (DtDatas1.Rows.Count > 0)
                {
                    GrdGrnSumm.DataSource = DtDatas1;
                }
                else
                {
                    MessageBox.Show("No Records Found", SW.strCompanyName);
                    GrdGrnSumm.DataSource = null;
                }

                DtDatas2 = BL.BreakDownReport("", txtmachineId.Text, txtEntryNo.Text, txtpriority.Text, txtProblem.Text, txtfromdt.Text, txttodt.Text, "", "Count");
                if (cmbtype.Text == "Summary")
                {
                    if (DtDatas2.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas2.Rows.Count; i++)
                        {
                            if (DtDatas2.Rows[i]["Status"].ToString() == "Completed")
                            {
                                TxtCompleted.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            else if (DtDatas2.Rows[i]["Status"].ToString() == "Pending")
                            {
                                TxtPend.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            else if (DtDatas2.Rows[i]["Status"].ToString() == "Waiting for Acknowledge")
                            {
                                TxtAck.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            else if (DtDatas2.Rows[i]["Status"].ToString() == "Total")
                            {
                                TxtTotal.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            
                        }
                    }
                }
                if (cmbtype.Text == "Pending")
                {
                    if (DtDatas2.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas2.Rows.Count; i++)
                        {
                            //if (DtDatas2.Rows[i]["Status"].ToString() == "Completed")
                            //{
                            //    TxtCompleted.Text = DtDatas2.Rows[i]["Status"].ToString();
                            //}
                             if (DtDatas2.Rows[i]["Status"].ToString() == "Pending")
                            {
                                TxtPend.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            //else if (DtDatas2.Rows[i]["Status"].ToString() == "Waiting for Acknowledge")
                            //{
                            //    TxtAck.Text = DtDatas2.Rows[i]["Status"].ToString();
                            //}
                            else if (DtDatas2.Rows[i]["Status"].ToString() == "Total")
                            {
                                TxtTotal.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }

                        }
                    }
                }
                if (cmbtype.Text == "Waiting For Acknowledge")
                {
                    if (DtDatas2.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas2.Rows.Count; i++)
                        {
                           
                            if (DtDatas2.Rows[i]["Status"].ToString() == "Waiting for Acknowledge")
                            {
                                TxtAck.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            else if (DtDatas2.Rows[i]["Status"].ToString() == "Total")
                            {
                                TxtTotal.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                        }
                    }
                }
                if (cmbtype.Text == "Completed")
                {
                    if (DtDatas2.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas2.Rows.Count; i++)
                        {

                            if (DtDatas2.Rows[i]["Status"].ToString() == "Completed")
                            {
                                TxtCompleted.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                            else if (DtDatas2.Rows[i]["Status"].ToString() == "Total")
                            {
                                TxtTotal.Text = DtDatas2.Rows[i]["Cnt"].ToString();
                            }
                        }
                    }
                }
                //subtotal1();

                // SW.SWRowHeaderNocomp(GrdGrnSumm);
            }
            else
            {
                MessageBox.Show("Please Select Any one Type");
                return;
            }
            GrdGrnSumm.AutoSizeCols();
            //}
        }

        private void dtfrom_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtfromdt.Text != "")
                {
                    if (txttodt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(txttodt.Text), Convert.ToDateTime(txtfromdt.Text), "To Date") == false)
                        {
                            txtfromdt.Text = "";
                            txtfromdt.Focus();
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

        private void dtfrom_ValueChanged(object sender, EventArgs e)
        {
            txtfromdt.Text = Convert.ToDateTime(dtfrom.Text).ToString("dd/MM/yyyy");
        }

        private void dtTo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txttodt.Text != "")
                {
                    if (txtfromdt.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(txtfromdt.Text), Convert.ToDateTime(txttodt.Text), "From Date") == false)
                        {
                            txttodt.Text = "";
                            txttodt.Focus();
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

        private void dtTo_ValueChanged(object sender, EventArgs e)
        {
            txttodt.Text = Convert.ToDateTime(dtTo.Text).ToString("dd/MM/yyyy");
        }

        private void label12_Click(object sender, EventArgs e)
        {

        }

        private void txtmachineId_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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
            try
            {
                switch (_strOpt)
                {
                    case "Machine":
                        if (cmbtype.Text != "")
                        {
                            if (cmbtype.Text == "Pending")
                            {
                                string str = "select  distinct a.ItemCode,c.ItemName  from Tbl_MacBrDownRequestHd a,Tbl_MaintainMachineHd c where a.ItemCode=c.ItemCode and a.EntryNo not in(select  RequisitionNo from Tbl_MBDMaintainanceHD)";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Category=" + "'" + txtpriority.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Machine", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (cmbtype.Text == "Completed")
                            {
                                string str = "select  distinct a.ItemCode,c.ItemName  from Tbl_MBDMaintainanceAcKnowlHD a,Tbl_MaintainMachineHd c,Tbl_MacBrDownRequestHd b where a.ItemCode=c.ItemCode and b.EntryNo=a.RequisitionNo";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequisitionNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.Category=" + "'" + txtpriority.Text + "'";
                                }

                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Machine", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (cmbtype.Text == "Waiting For Acknowledge")
                            {
                                string str = "select  distinct a.ItemCode,c.ItemName  from Tbl_MBDMaintainanceHD a,Tbl_MaintainMachineHd c,Tbl_MacBrDownRequestHd b where a.ItemCode=c.ItemCode and b.EntryNo=a.RequisitionNo and a.RequisitionNo not in(select  RequisitionNo from Tbl_MBDMaintainanceAcKnowlHD)";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RequisitionNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.Category=" + "'" + txtpriority.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Machine", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (cmbtype.Text == "Summary")
                            {
                                string str = "select  distinct a.ItemCode,c.ItemName  from Tbl_MacBrDownRequestHd a,Tbl_MaintainMachineHd c where a.ItemCode=c.ItemCode ";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Category=" + "'" + txtpriority.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Machine", "a.ItemCode", "c.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }
                        break;
                    case "Problem":
                        if (cmbtype.Text != "")
                        {
                            if (cmbtype.Text == "Pending")
                            {
                                string str = "select distinct natureoffault from Tbl_MacBrDownRequestHd where entryno not in(select requisitionno from Tbl_MBDMaintainanceHD)";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "Category=" + "'" + txtpriority.Text + "'";
                                }
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Problem", "natureoffault", "", this, "where", "Problem", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (cmbtype.Text == "Waiting For Acknowledge")
                            {
                                string str = "select distinct natureoffault from Tbl_MacBrDownRequestHd where entryno not in(select requisitionno from Tbl_MBDMaintainanceAcKnowlHD)";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "Category=" + "'" + txtpriority.Text + "'";
                                }

                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Problem", "natureoffault", "", this, "where", "Problem", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (cmbtype.Text == "Completed")
                            {
                                string str = "select distinct natureoffault from Tbl_MacBrDownRequestHd where 1=1";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "Category=" + "'" + txtpriority.Text + "'";
                                }
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Problem", "natureoffault", "", this, "where", "Problem", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (cmbtype.Text == "Summary")
                            {
                                string str = "select distinct natureoffault from Tbl_MacBrDownRequestHd where 1=1";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "Category=" + "'" + txtpriority.Text + "'";
                                }
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Problem", "natureoffault", "", this, "where", "Problem", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }
                        break;
                    case "Priority":
                        if (cmbtype.Text != "")
                        {
                            if (cmbtype.Text == "Pending")
                            {
                                string str = "select distinct Category from Tbl_MacBrDownRequestHd where entryno not in(select requisitionno from Tbl_MBDMaintainanceHD)";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Priority", "Category", "", this, "where", "Priority", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (cmbtype.Text == "Waiting For Acknowledge")
                            {
                                string str = "select distinct Category from Tbl_MacBrDownRequestHd where entryno not in(select requisitionno from Tbl_MBDMaintainanceAcKnowlHD)";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }

                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Priority", "Category", "", this, "where", "Priority", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (cmbtype.Text == "Completed")
                            {
                                string str = "select distinct Category from Tbl_MacBrDownRequestHd where 1=1";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Priority", "Category", "", this, "where", "Priority", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (cmbtype.Text == "Summary")
                            {
                                string str = "select distinct Category from Tbl_MacBrDownRequestHd where 1=1";
                                if (txtEntryNo.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryNo=" + "'" + txtEntryNo.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "Priority", "Category", "", this, "where", "Priority", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
                        }
                        break;

                    case "EntryNo":
                        if (cmbtype.Text != "")
                        {
                            if (cmbtype.Text == "Pending")
                            {
                                string str = "select distinct EntryNo,EntryDate from Tbl_MacBrDownRequestHd where EntryNo not in(select RequisitionNo from Tbl_MBDMaintainanceHD)";
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "Category=" + "'" + txtpriority.Text + "'";

                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "EntryNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbtype.Text == "Waiting For Acknowledge")
                            {
                                string str = "select distinct a.RequisitionNo,b.EntryDate from Tbl_MBDMaintainanceHD a,Tbl_MacBrDownRequestHd  b where a.RequisitionNo=b.EntryNo and a.RequisitionNo not in(select RequisitionNo from Tbl_MBDMaintainanceAcKnowlHD  where AcknowledgeStatus='Completed')  and a.EntryNo not in(select distinct  MaintainanceNo  from Tbl_MBDMaintainanceAcKnowlHD)";
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.Category=" + "'" + txtpriority.Text + "'";

                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "EntryNo", "a.RequisitionNo", "b.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (cmbtype.Text == "Completed")
                            {
                                string str = " select distinct a.RequisitionNo,b.EntryDate from Tbl_MBDMaintainanceAcKnowlHD a, Tbl_MacBrDownRequestHd b  where a.RequisitionNo=b.EntryNo";
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.Category=" + "'" + txtpriority.Text + "'";

                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "EntryNo", "a.RequisitionNo", "b.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (cmbtype.Text == "Summary")
                            {
                                string str = "select distinct EntryNo,EntryDate from Tbl_MacBrDownRequestHd where 1=1 ";
                                if (txtmachineId.Text != "")
                                {
                                    str = str + " " + "and" + " " + "ItemCode=" + "'" + txtmachineId.Text + "'";
                                }
                                if (txtProblem.Text != "")
                                {
                                    str = str + " " + "and" + " " + "NatureOfFault=" + "'" + txtProblem.Text + "'";
                                }
                                if (txtpriority.Text != "")
                                {
                                    str = str + " " + "and" + " " + "Category=" + "'" + txtpriority.Text + "'";

                                }
                                if (txtfromdt.Text != "" && txttodt.Text != "")
                                {
                                    str = str + " " + "and" + " " + "EntryDate  BETWEEN CONVERT(Datetime,'" + txtfromdt.Text + "', 103) and CONVERT(DATETIME,'" + txttodt.Text + "', 103)";
                                }
                                SW.SWComSearch(str, "EntryNo", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                         
                        }
                        else
                        {
                            MessageBox.Show("Please select any one Type");
                            return;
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
                    case "Machine":
                        txtmachineId.Text = FrmView.listvar;
                        txtmachineName.Text = FrmView.ListSubVar;
                        break;
                    case "EntryNo":
                        txtEntryNo.Text = FrmView.listvar;
                        break;
                    case "Problem":
                        txtProblem.Text = FrmView.listvar;
                        break;
                    case "Priority":
                        txtpriority.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            txtmachineId.Text = "";
            txtmachineName.Text = "";
            txtEntryNo.Text = "";
            txtProblem.Text = "";
            txtpriority.Text = "";
            TxtAck.Text = "";
            TxtCompleted.Text = "";
            TxtTotal.Text = "";
            TxtPend.Text = "";  
            GrdGrnSumm.DataSource = null;
            GrdGrnSumm.Rows.Count = 1;
            txtfromdt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txttodt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txttodt.Text).ToString("MM/dd/yyyy")) == false)
            {
                txttodt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }

        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdGrnSumm.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdGrnSumm.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdGrnSumm.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void txtmachineId_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmachineId_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void txtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtmachineId_Enter(object sender, EventArgs e)
        {
            label11.Visible = true;
        }

        private void txtmachineId_Leave(object sender, EventArgs e)
        {
            label11.Visible = false;
        }

        private void txtEntryNo_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;

        }

        private void txtEntryNo_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void cmbtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            txtmachineId.Text = "";
            txtmachineName.Text = "";
            txtEntryNo.Text = "";
            txtProblem.Text = "";
            txtpriority.Text = "";
            TxtAck.Text = "";
            TxtCompleted.Text = "";
            TxtTotal.Text = "";
            TxtPend.Text = "";  
            GrdGrnSumm.DataSource = null;
            GrdGrnSumm.Rows.Count = 1;
            txtfromdt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            txttodt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(txttodt.Text).ToString("MM/dd/yyyy")) == false)
            {
                txttodt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void txtpriority_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void txtpriority_Leave(object sender, EventArgs e)
        {
            label12.Visible = false;
        }

        private void txtpriority_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    Callsearch("Priority");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void txtpriority_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Priority");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpriority_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Priority");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtProblem_Enter(object sender, EventArgs e)
        {
            label9.Visible = true;
        }

        private void txtProblem_Leave(object sender, EventArgs e)
        {
            label9.Visible = false;
        }

        private void txtProblem_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    Callsearch("Problem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select any one Type");
                    return;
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

        private void txtProblem_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {

                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Problem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Select the Report Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtProblem_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (cmbtype.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Problem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BreakDownRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

                else
                {
                    MessageBox.Show("Select the Report Type");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void label13_Click(object sender, EventArgs e)
        {

        }

        private void txtfromdt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txtfromdt);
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

        private void txttodt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, txttodt);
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
    }
}
