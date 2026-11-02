using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmMatReturn : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();             
        int _intIncNo;
        String StrAction, ErrorResult, Approveditem;
       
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

        public FrmMatReturn()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {

                        TxtAccYear.Text = MdlAuto.StrAccYearNew;
                        _intIncNo = SW.SWGetMaxCode("Tbl_MatReturnHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                        TxtRetNo.Text ="MR" +  Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtRetDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtRetDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtRetDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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



        private void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        _intIncNo = SW.SWGetMaxCode("Tbl_MatReturnHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                        TxtRetNo.Text ="MR" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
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




        private void FrmMatReturn_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdMatReturn);
                SW.SWRowHeaderNo(GrdMatReturn);
                SW.SetFunctionalrights("Production", "Material Return");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode .Focus();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                if (BtnSubmit.Text == "&Submit")
                {
                    chkDeviation.Enabled = true;
                }
                else
                {
                    chkDeviation.Enabled = false;
                }
                //FillGrid();
                SW1.DatePickerValidation(Dtp1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void FrmMatReturn_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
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
                else if (StrAction == "Delete")
                {
                    StrFlagtype = "Delete";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void InsertTable(string Type)
        {
            try
            {
                if (chkDeviation.Checked == false)
                {
                    if (ChkStockQty() == false)
                    {
                        return;
                    }
                }


                if (StrAction == "Save")
                {
                    CodeGenNew();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                int j = 1;
                string com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ReturnNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ProductCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ProductName", typeof(string)));
                DtData.Columns.Add(new DataColumn("GroupName", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
                DtData.Columns.Add(new DataColumn("IssueQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReturnQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
                DtData.Columns.Add(new DataColumn("Reason", typeof(String)));
                DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("ReturnType", typeof(String)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdMatReturn.RowCount - 1; i++)
                {

                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[9].Value) > 0)
                    {

                        DRow = DtData.NewRow();
                        DRow["ReturnNo"] = com.ToString();
                        DRow["ProductCode"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[1].Value);
                        DRow["ProductName"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[3].Value);
                        DRow["GroupName"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        DRow["ItemCode"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[5].Value);
                        DRow["ItemName"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[7].Value);
                        DRow["IssueQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[8].Value);
                        DRow["ReturnQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[9].Value);
                        DRow["UOM"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[11].Value);
                        DRow["Reason"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[12].Value);
                        //DRow["JobCardNo"] = Convert.ToString(TxtLocationCode.Text + GrdMatReturn.Rows[i].Cells[0].Value);
                        DRow["JobCardNo"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value);
                        DRow["ReturnType"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[11].Value);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        Approveditem = Approveditem + "Item " + " " + j + ":" + " " + Convert.ToString(GrdMatReturn.Rows[i].Cells[5].Value) + "  " + "----> " + Convert.ToString(GrdMatReturn.Rows[i].Cells[7].Value) + "  " + " = " + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[9].Value) + "  " + Convert.ToString(GrdMatReturn.Rows[i].Cells[10].Value) + "  " + Convert.ToString(GrdMatReturn.Rows[i].Cells[12].Value)+ Environment.NewLine;
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                        j++;
                    }

                }

                String SChkFlag;
                if (ChkEndBit.Checked == true)
                {
                    SChkFlag = "1";
                }
                else
                {
                    SChkFlag = "0";
                }

                String ChkDeviationFlag;
                if (chkDeviation.Checked == true)
                {
                    ChkDeviationFlag = "1";
                }
                else
                {
                    ChkDeviationFlag = "0";
                }

                DtInsert = BL.MatReturn(com.ToString(), TxtRetDt.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtLocationCode.Text + TxtIssueNo.Text, TxtIssueDt.Text, TxtRetBy.Text,
                SChkFlag, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                Type, DtAllocate, TxtLocationCode.Text, ChkDeviationFlag);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {

                    MessageBox.Show("Return No : " + " " + _intIncNo + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                  
                    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        FrmRptView frmrep = new FrmRptView("Reports\\MaterialReturn.rpt", ("({Tbl_MatReturnHd.ReturnNo} = '") + TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();

                        FrmRptView frmrep2 = new FrmRptView("Reports\\MaterialReturn.rpt", ("({Tbl_MatReturnHd.ReturnNo} = '") + TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text + "')", "Bt", "", "", 0, "");
                        frmrep2.Show();
                        frmrep2.BringToFront();
                    }
                    //if (chkDeviation.Checked == true)
                    //{
                    //    if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //    {
                    //        LoadReport();
                    //    }
                    //}
                  
                    DtData.Rows.Clear();
                    GrdMatReturn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Material Return");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MatRet":
                        if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select distinct A.ReturnNo,A.ReturnDt,A.IssueNo,A.IssueDt from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "'and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatRet", "A.ReturnNo", "A.ReturnDt", this, "where", "Material Return No", "Material Return Date", "Desc", "A.IssueNo", "Issue No", "A.IssueDt", "Issue Date", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSJobInitiation.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select distinct A.ReturnNo,A.ReturnDt,A.IssueNo,A.IssueDt from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and B.JobCardNo = '" + TxtSJobInitiation.Text + "'and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatRet", "A.ReturnNo", "A.ReturnDt", this, "where", "Material Return No", "Material Return Date", "Desc", "A.IssueNo", "Issue No", "A.IssueDt", "Issue Date", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select distinct A.ReturnNo,A.ReturnDt,A.IssueNo,A.IssueDt from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and B.ProductCode = '" + TxtSItemCode.Text + "'and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatRet", "A.ReturnNo", "A.ReturnDt", this, "where", "Material Return No", "Material Return Date", "Desc", "A.IssueNo", "Issue No", "A.IssueDt", "Issue Date", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSJobInitiation.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select distinct A.ReturnNo,A.ReturnDt,A.IssueNo,A.IssueDt from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and B.JobCardNo = '" + TxtSJobInitiation.Text + "' and B.ProductCode = '" + TxtSItemCode.Text + "'and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatRet", "A.ReturnNo", "A.ReturnDt", this, "where", "Material Return No", "Material Return Date", "Desc", "A.IssueNo", "Issue No", "A.IssueDt", "Issue Date", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        
                        break;
                    case "Issue":
                        if (TxtLocationCode.Text != "")
                        {
                            //SW.SWComSearch("Select distinct a.IssueNo,a.IssueDate,a.RequestNo,a.RequestDate,b.JobCardNo,c.ItemName from Tbl_MatIssHd a,Tbl_ItemIssueStock b,ViwItemDetails c where  a.IssueNo=b.IssueNo and b.FgItemCode=c.ItemCode and b.IssueQty>0 and  a.LocationCode ='" + TxtLocationCode.Text + "'  and  b.JobCardNo in(select distinct JobCardNo  from ViwJobCardProdPnd)", "Issue", "a.IssueNo", "a.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "a.RequestNo", "Request No", "a.RequestDate", "Request Date", "b.JobCardNo", "JobCard No", "c.ItemName", "Product Name", "", "", "", 0, "");
                            SW.SWComSearch("Select distinct a.IssueNo,a.IssueDate,a.RequestNo,a.RequestDate,b.JobCardNo,c.ItemName from Tbl_MatIssHd a,Tbl_ItemIssueStock b,ViwItemDetails c where  a.IssueNo=b.IssueNo and b.FgItemCode=c.ItemCode and b.IssueQty>0 and  a.LocationCode ='" + TxtLocationCode.Text + "'  and  a.IssueDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) ", "Issue", "a.IssueNo", "a.IssueDate", this, "where", "Issue No", "Issue Date", "Desc", "a.RequestNo", "Request No", "a.RequestDate", "Request Date", "b.JobCardNo", "JobCard No", "c.ItemName", "Product Name", "", "", "", 0, "");
                        }
                        break;
                    case "Emp":
                        if (TxtLocationCode.Text != "")
                        {
                            SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "Emp", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_MatReturnHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SJobCard":
                        if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSMRN.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.JobCardNo,B.ProductCode,B.ProductName from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ProductCode", this, "where", "JobCard No", "Product Code", "Asc", "B.ProductName", "Product Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSMRN.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.JobCardNo,B.ProductCode,B.ProductName from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.ReturnNo = '" + TxtSMRN.Text + "'", "SJobCard", "B.JobCardNo", "B.ProductCode", this, "where", "JobCard No", "Product Code", "Asc", "B.ProductName", "Product Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSMRN.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.JobCardNo,B.ProductCode,B.ProductName from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and B.ProductCode = '" + TxtSItemCode.Text + "'", "SJobCard", "B.JobCardNo", "B.ProductCode", this, "where", "JobCard No", "Product Code", "Asc", "B.ProductName", "Product Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSMRN.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.JobCardNo,B.ProductCode,B.ProductName from Tbl_MatReturnHd A,Tbl_MatReturnDt B where A.ReturnNo = B.ReturnNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.ReturnNo = '" + TxtSMRN.Text + "' and B.ProductCode = '" + TxtSItemCode.Text + "'", "SJobCard", "B.JobCardNo", "B.ProductCode", this, "where", "JobCard No", "Product Code", "Asc", "B.ProductName", "Product Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        break;

                    case "SItem":
                        if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSMRN.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.ProductCode,B.ProductName,B.ItemCode,B.ItemName,c.CustomerPartNo  from Tbl_MatReturnHd A,Tbl_MatReturnDt B,Tbl_itemhd c where A.ReturnNo = B.ReturnNo and b.ItemCode=c.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "B.ProductCode", "B.ProductName", this, "where", "Product Code", "Product Name", "Asc", "B.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSMRN.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.ProductCode,B.ProductName,B.ItemCode,B.ItemName,c.CustomerPartNo  from Tbl_MatReturnHd A,Tbl_MatReturnDt B,Tbl_itemhd c  where A.ReturnNo = B.ReturnNo and b.ItemCode=c.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.ReturnNo = '" + TxtSMRN.Text + "'", "SItem", "B.ProductCode", "B.ProductName", this, "where", "Product Code", "Product Name", "Asc", "B.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSMRN.Text) && !String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.ProductCode,B.ProductName,B.ItemCode,B.ItemName,c.CustomerPartNo  from Tbl_MatReturnHd A,Tbl_MatReturnDt B,Tbl_itemhd c  where A.ReturnNo = B.ReturnNo and b.ItemCode=c.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and B.JobCardNo = '" + TxtSJobInitiation.Text + "'", "SItem", "B.ProductCode", "B.ProductName", this, "where", "Product Code", "Product Name", "Asc", "B.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSMRN.Text) && !String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        {
                            SW.SWComSearch("select DISTINCT B.ProductCode,B.ProductName,B.ItemCode,B.ItemName,c.CustomerPartNo  from Tbl_MatReturnHd A,Tbl_MatReturnDt B,Tbl_itemhd c  where A.ReturnNo = B.ReturnNo and b.ItemCode=c.ItemCode and A.AccYear='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ReturnDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) and A.ReturnNo = '" + TxtSMRN.Text + "' and B.JobCardNo = '" + TxtSJobInitiation.Text + "'", "SItem", "B.ProductCode", "B.ProductName", this, "where", "Product Code", "Product Name", "Asc", "B.ItemCode", "Item Code", "B.ItemName", "Item Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        break;

                    case "DeviationItem":
                        SW.SWComSearch("SELECT DISTINCT ItemCode,ItemName,UOM FROM Tbl_ItemHd", "DeviationItem", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "MatRet":
                        TxtSMRN.Text = FrmView.listvar;
                        break;

                    case "Location":
                         TxtRetDt.Clear();TxtRetNo.Clear();TxtIssueNo.Clear();TxtIssueDt.Clear();TxtRetBy.Clear();
                        //SW.SWCntrlsClear(this);
                        GrdMatReturn.Rows.Clear();
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtIssueNo.Focus();
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SJobCard":
                        TxtSJobInitiation.Text = FrmView.listvar;
                        break;

                    case "SItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Issue":
                        String IssueNo = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtIssueNo.Text = IssueNo;
                        if (Convert.ToString(FrmView.ListSubVar) == "")
                        {
                            TxtIssueDt.Text = "";
                        }
                        else
                        {
                            TxtIssueDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        }

                        GrdMatReturn.Rows.Clear();
                        DataTable DT = new DataTable();
                        DT = BL.SelectMatReturn("",FrmView.listvar,"","","","","FillMatIssue");

                        for (int i = 0; i < DT.Rows.Count; i++)
                        {
                            GrdMatReturn.Rows.Add();
                            //GrdMatReturn.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                            GrdMatReturn.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                            GrdMatReturn.Rows[i].Cells[1].Value = DT.Rows[i]["ProductCode"].ToString();
                            GrdMatReturn.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", DT.Rows[i]["ProductCode"].ToString());
                            GrdMatReturn.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DT.Rows[i]["ProductCode"].ToString());
                            GrdMatReturn.Rows[i].Cells[4].Value = SW.SWGet_Name("SubGroup", "ViwItemDetails", "ItemCode", DT.Rows[i]["ProductCode"].ToString());
                            GrdMatReturn.Rows[i].Cells[5].Value = DT.Rows[i]["ItemCode"].ToString();
                            GrdMatReturn.Rows[i].Cells[6].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                            GrdMatReturn.Rows[i].Cells[7].Value = DT.Rows[i]["ItemName"].ToString();
                            GrdMatReturn.Rows[i].Cells[8].Value = DT.Rows[i]["IssueQty"].ToString();
                            GrdMatReturn.Rows[i].Cells[10].Value = DT.Rows[i]["Uom"].ToString();
                            GrdMatReturn.Rows[i].Cells[11].Value = "Defect";
                        }

                break;

                    case "Emp":
                        TxtRetBy.Text = FrmView.ListSubVar;
                        GrdMatReturn.Focus();
                        break;

                    case "DeviationItem":
                         int RowCount = GrdMatReturn.RowCount;
                         if ((GrdMatReturn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdMatReturn, FrmView.listvar, FrmView.ListSubVar, 5, 7))
                            {
                                RowCount = GrdMatReturn.RowCount;
                                GrdMatReturn.Rows.Add();
                                GrdMatReturn.Rows[RowCount - 1].Cells[5].Value = FrmView.listvar;
                                GrdMatReturn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar;
                                GrdMatReturn.Rows[RowCount - 1].Cells[10].Value = FrmView.ListSubVar1;
                                GrdMatReturn.Rows[RowCount - 1].Cells[9].Selected = true;
                                GrdMatReturn.CurrentCell = GrdMatReturn.Rows[RowCount - 1].Cells[9];
                            }
                            else
                            {
                                MessageBox.Show("Item Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdMatReturn, FrmView.listvar, FrmView.ListSubVar, 5, 7))
                            {
                                GrdMatReturn.CurrentRow.Cells[5].Value = FrmView.listvar;
                                GrdMatReturn.CurrentRow.Cells[7].Value = FrmView.ListSubVar;
                                GrdMatReturn.CurrentRow.Cells[10].Value = FrmView.ListSubVar1;
                                GrdMatReturn.CurrentRow.Cells[9].Selected = true;
                                GrdMatReturn.CurrentCell = GrdMatReturn.CurrentRow.Cells[9];
                            }
                            else
                            {
                                MessageBox.Show("Item Already Exists", SW.strCompanyName);
                            }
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

        public void DisplayHeaderTable(String ReturnNo, String Type)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectMatReturn("",ReturnNo,"","","","", Type);
                if (DT.Rows.Count > 0)
                {

                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        String SChkDeviation;
                        SChkDeviation = Convert.ToString(DT.Rows[i]["Deviation"].ToString());
                        if (Convert.ToString(SChkDeviation) == Convert.ToString("1"))
                        {
                            chkDeviation.Checked = true;
                        }
                        else
                        {
                            chkDeviation.Checked = false;
                        }

                        TxtAccYear.Text = DT.Rows[i]["AccYear"].ToString();
                        if (Convert.ToString(DT.Rows[i]["ReturnDt"]) == "")
                        {
                            TxtRetDt.Text = "";
                        }
                        else
                        {
                            TxtRetDt.Text = (Convert.ToDateTime(DT.Rows[i]["ReturnDt"]).ToString("dd/MM/yyyy"));
                        }
                        TxtIssueNo.Text = DT.Rows[i]["IssueNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));

                        if (Convert.ToString(DT.Rows[i]["IssueDt"]) == "")
                        {
                            TxtIssueDt.Text = "";
                        }
                        else
                        {
                            TxtIssueDt.Text = (Convert.ToDateTime(DT.Rows[i]["IssueDt"]).ToString("dd/MM/yyyy"));
                        }
                        TxtRetBy.Text = DT.Rows[i]["ReturnBy"].ToString();
                        String SChkFlag;
                        SChkFlag = Convert.ToString(DT.Rows[i]["EndBit"].ToString());
                        if (Convert.ToString(SChkFlag) == Convert.ToString("1"))
                        {
                            ChkEndBit.Checked = true;
                        }
                        else
                        {
                            ChkEndBit.Checked = false;
                        }
                        TxtRemarks.Text = DT.Rows[i]["Remark"].ToString();                       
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

        public void DisplayDtTable(String ReturnNo, String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMatReturn("",ReturnNo,"","","","", Type);
                if (dt.Rows.Count > 0)
                {
                    GrdMatReturn.Rows.Clear();
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdMatReturn.Rows.Add();
                        //GrdMatReturn.Rows[i].Cells[0].Value = dt.Rows[i]["JobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        GrdMatReturn.Rows[i].Cells[0].Value = dt.Rows[i]["JobCardNo"].ToString();
                        GrdMatReturn.Rows[i].Cells[1].Value = dt.Rows[i]["ProductCode"].ToString();
                        GrdMatReturn.Rows[i].Cells[3].Value = dt.Rows[i]["ProductName"].ToString();
                        GrdMatReturn.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", dt.Rows[i]["ProductCode"].ToString());

                      
                        GrdMatReturn.Rows[i].Cells[4].Value = dt.Rows[i]["GroupName"].ToString();
                        GrdMatReturn.Rows[i].Cells[5].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdMatReturn.Rows[i].Cells[6].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        GrdMatReturn.Rows[i].Cells[7].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdMatReturn.Rows[i].Cells[8].Value = dt.Rows[i]["IssueQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[9].Value = dt.Rows[i]["ReturnQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[10].Value = dt.Rows[i]["UOM"].ToString();
                        GrdMatReturn.Rows[i].Cells[11].Value = dt.Rows[i]["ReturnType"].ToString();
                        GrdMatReturn.Rows[i].Cells[12].Value = dt.Rows[i]["Reason"].ToString();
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

        private void TxtRetNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }
      
        private void TxtRetDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                e.Handled = true;

                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWDate(keyascii, TxtRetDt);
                    //    }
                    //    else
                    //    {
                    //        e.Handled = true;
                    //    }
                    //}
                    //else
                    //{
                    //    e.Handled = false;
                    //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtIssueDt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWDate(keyascii, TxtIssueDt);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}  
        }

        private void TxtRetDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls4, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtRetDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtRetDt.Text.Length < 10)
                {
                    SW.IsDate(TxtRetDt.Text);
                    TxtRetDt.Clear();
                   
                }
                else
                {
                    if (SW1.ValidateLeafYear(TxtRetDt) == false)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtRetDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("MRN Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtRetDt.Clear();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid date");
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

        private void TxtIssueDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Dtp2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtIssueDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;

                if (TxtIssueDt.Text.Length < 10)
                {
                    SW.IsDate(TxtIssueDt.Text);
                    TxtIssueDt.Clear();
                  
                }
                else if (TxtIssueDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Issue Date", Convert.ToDateTime(TxtRetDt.Text), Convert.ToDateTime(TxtIssueDt.Text), "MRN Date") == false)
                    {
                        TxtIssueDt.Clear();
                       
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

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                 TxtRetDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");   
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtIssueDt.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdMatReturn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if (chkDeviation.Checked == true)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (GrdMatReturn.CurrentCell.ColumnIndex == 5)
                        {
                            Callsearch("DeviationItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                            FrmV.Show(this);
                        }
                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdMatReturn,4, 13);
                    }
                }
                else
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdMatReturn, 0, 13);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdMatReturn);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMatReturn.Rows.Insert(GrdMatReturn.CurrentRow.Index, DataGrid);
                }               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }              
        }

        private void TxtRetNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtRetNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_MatReturnHd", "ReturnNo", TxtRetNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtRetNo.Text = "";
                            TxtRetNo.Focus();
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

        private void TxtIssueNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int KeyDown = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("Issue");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtIssueNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Issue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtRetBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int KeyDown = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("Emp");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtRetBy_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtRetBy_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls3, lblhelp, 0);
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtIssueNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtIssueNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(lbls2, lblhelp, 0);
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void ChkQty()
        {
            try
            {
                double IssueQty, ReturnQty;
                for (int i = 0; i < GrdMatReturn.Rows.Count; i++)
                {
                    IssueQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[8].Value);
                    ReturnQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[9].Value);

                    if (IssueQty < ReturnQty)
                    {
                        MessageBox.Show("Return Quantity Should not be greater than Issue Quantity", SW.strCompanyName);
                        GrdMatReturn.Rows[i].Cells[9].Value = 0;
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

        private void GrdMatReturn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (chkDeviation.Checked == true)
                {
                    if (GrdMatReturn.CurrentCell.ColumnIndex == 5)
                    {
                        LblGrdHlp.Visible = true;
                    }
                    else
                    {
                        LblGrdHlp.Visible = false;
                    }
                }
                else
                {
                    ChkQty();
                    if (GrdMatReturn.RowCount > 1)
                    {
                        lblrow.Visible = true;
                    }
                    else
                    {
                        lblrow.Visible = false;
                    }
                    if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value) == "")
                    {
                        GrdMatReturn.CurrentRow.Cells[9].ReadOnly = true;
                        GrdMatReturn.CurrentRow.Cells[11].ReadOnly = true;
                    }
                    else
                    {
                        GrdMatReturn.CurrentRow.Cells[9].ReadOnly = false;
                        GrdMatReturn.CurrentRow.Cells[11].ReadOnly = false;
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

        private void GrdMatReturn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatReturn.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
                }
                LblInsRow.Visible = false;
                if (chkDeviation.Checked == false)
                {
                    ChkQty();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtRetBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Emp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtRetBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Emp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtIssueNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Issue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void FrmMatReturn_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Material Return");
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

        private void Dtp2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtIssueDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Issue Date", Convert.ToDateTime(TxtRetDt.Text), Convert.ToDateTime(TxtIssueDt.Text), "MRN Date") == false)
                    {
                        TxtIssueDt.Clear();
                        TxtIssueDt.Focus();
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

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[2].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 0)
                    {
                         
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "Material Return");
                        SW.SWFormButtonStatus(this, "Update");
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[5].Value);
                        TxtLocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[6].Value);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[2].Value)).Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtRetNo .Text = sps[0];
                        TxtAccYear.Text = sps[1];
                       
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "SelectDt");
                        TbCtrlMatRet.SelectedTab = Add;
                        TxtIssueNo.Focus();

                        if (BtnSubmit.Text == "&Submit")
                        {
                            chkDeviation.Enabled = true;
                        }
                        else
                        {
                            chkDeviation.Enabled = false;
                        }

                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();

                        DtInc = BL.SelectMatReturn("",Convert.ToString(GrdType.CurrentRow.Cells[2].Value),"","","","", "IncNo");
                        DtMaxInc = BL.SelectMatReturn("",Convert.ToString(GrdType.CurrentRow.Cells[2].Value),"","","","", "MaxIncNo");

                        if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        {
                            string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                            string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                            if (VarInc != VarIncMax)
                            {
                                MessageBox.Show("Update not allow", CompanyName);
                                return;

                            }
                        }


                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {

                        SW.SetFunctionalrights("Production", "Material Return");
                        SW.SWFormButtonStatus(this, "Delete");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("Return No", "Tbl_MatReturnInspHd", "ReturnNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "", "", "Material Return Inspection"))
                        {

                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                                return;
                            }


                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {

                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectMatReturn("",Convert.ToString(GrdType.CurrentRow.Cells[2].Value),"","","","", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtRetNo.Clear();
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void FillGrid()
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectMatReturn(TxtSLocCode.Text,TxtSMRN.Text,TxtSJobInitiation.Text,TxtSItemCode.Text,TxtFrom.Text,TxtTo.Text, "FillGrid");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    GrdType.DataSource = DT;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DT;
                    GrdType.Refresh();
                }
                /*GrdType.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ReturnNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ReturnDt"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["IssueNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationName"].ToString();
                }*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void FillGrid1()
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.SelectMatReturn(TxtSLocCode.Text, TxtSMRN.Text, TxtSJobInitiation.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "FillShow");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    GrdType.DataSource = DT;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DT;
                    GrdType.Refresh();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatReturn_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "MaterialReturnInspection", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "MaterialReturnInspection", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSMRN_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.SelectMatReturn("",TxtSMRN.Text,"","","","", "TxtChanged");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    GrdType.DataSource = DT;
                    SW.SWRowHeaderNo(GrdType);
                }
                /*for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ReturnNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ReturnDt"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["IssueNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationName"].ToString();
                }*/
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSMRN_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MatRet");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSMRN_Enter(object sender, EventArgs e)
        {
            try
            {
                label7.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSMRN_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MatRet");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSMRN_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MatRet");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSMRN_Leave(object sender, EventArgs e)
        {
            try
            {
                label7.Visible = false;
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
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSJobInitiation.Clear();
                TxtSMRN.Clear(); 
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSMRN.Focus();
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

                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                        return;
                    }

                    DataTable DtInc = new DataTable();
                    DataTable DtMaxInc = new DataTable();
                    DtInc = BL.SelectMatReturn("", Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text), "", "", "", "", "IncNo");
                    DtMaxInc = BL.SelectMatReturn("", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "", "", "MaxIncNo");
                    if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                    {
                        string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        if (VarInc != VarIncMax)
                        {
                            MessageBox.Show("Update not allow", CompanyName);
                            return;

                        }
                    }
                    StrAction = "Update";
                }

                if (chkDeviation.Checked == false)
                {
                    if (ChkStockQty() == false)
                    {
                        return;
                    }
                }
                

                if (TxtRetNo.Text == "")
                {
                    MessageBox.Show("Rework No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtRetNo.Focus();
                }
                else
                {
                    if (chkDeviation.Checked == true)
                    {
                        GrdMatReturn.Tag = "OOOOOSOSONSOS";
                        if (SW.SWGridValidate(GrdMatReturn))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                    else
                    {
                        GrdMatReturn.Tag = "SSOSSSOSNOSSO";
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GrdMatReturn))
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
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    GrdMatReturn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Material Return");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, StrAction);
                    BtnSubmit.Text = "&Submit";
                    if (BtnSubmit.Text == "&Submit")
                    {
                        chkDeviation.Enabled = true;
                    }
                    else
                    {
                        chkDeviation.Enabled = false;
                    }
                    TxtLocationCode.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TbCtrlMatRet_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlMatRet.SelectedTab.Text == "Edit")
                {
                    GrdMatReturn.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6); 
                    if (BtnSubmit.Text == "&Submit")
                    {
                        chkDeviation.Enabled = true;
                    }
                    else
                    {
                        chkDeviation.Enabled = false;
                    }
                    FillGrid();
                }
                if (StrAction == "Cancel")
                {
                    GrdMatReturn.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    if (BtnSubmit.Text == "&Submit")
                    {
                        chkDeviation.Enabled = true;
                    }
                    else
                    {
                        chkDeviation.Enabled = false;
                    }
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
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
                SW.VisibleF1Hlp(LblLoc, lblhelp, 0);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp.Visible = false;
                CodeGen();
            }
        }

        private void GrdMatReturn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdMatReturn);
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, label7, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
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
                        //TxtFrom.Focus();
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
          
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtFrom.Clear();
                        }
                        else
                        {

                            FillGrid();
                        }
                    }
                }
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
                if (DTP5.Text != "")
                {

                    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                        else
                        {

                            FillGrid();
                        }
                    }
                }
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
                if (DTP6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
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

        private void TxtSJobInitiation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobInitiation_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobInitiation, label7, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSJobInitiation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobInitiation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSJobInitiation_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtSJobInitiation_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSItemName, label7, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void GrdMatReturn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (chkDeviation.Checked == true)
            {
                if (GrdMatReturn.CurrentCell.ColumnIndex == 4)
                {
                    Callsearch("DeviationItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                    FrmV.Show(this);
                }
            }
        }

        private void chkDeviation_CheckedChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdMatReturn.Rows.Clear();
                TxtLocationCode.Clear();
                TxtLocationName.Clear();
                TxtRetDt.Clear();
                TxtRetNo.Clear();
                TxtIssueNo.Clear();
                TxtIssueDt.Clear();
                TxtRetBy.Clear();
            }
            if (chkDeviation.Checked == true)
            {
                TxtIssueNo.Enabled = false; TxtIssueDt.Enabled = false; TxtRetBy.Enabled = false; Dtp2.Enabled = false;
                GrdMatReturn.Columns[0].Visible = false; GrdMatReturn.Columns[1].Visible = false; GrdMatReturn.Columns[2].Visible = false; GrdMatReturn.Columns[3].Visible = false;
                GrdMatReturn.Columns[4].Visible = false; GrdMatReturn.Columns[11].Visible = false; GrdMatReturn.Columns[6].Visible = false; 
                GrdMatReturn.Columns[12].Width = 550; GrdMatReturn.Columns[9].ReadOnly = false; GrdMatReturn.Columns[8].Visible = false;
            }
            else
            {
                TxtIssueNo.Enabled = true; TxtIssueDt.Enabled = true; TxtRetBy.Enabled = true; Dtp2.Enabled = true;
                GrdMatReturn.Columns[0].Visible = true; GrdMatReturn.Columns[1].Visible = true;
                GrdMatReturn.Columns[2].Visible = true; GrdMatReturn.Columns[3].Visible = true;
                GrdMatReturn.Columns[4].Visible = true; GrdMatReturn.Columns[11].Visible = true; GrdMatReturn.Columns[6].Visible = true;
                GrdMatReturn.Columns[8].Visible = true; GrdMatReturn.Columns[12].Width = 150;
            }
        }

        private void GrdMatReturn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (chkDeviation.Checked == true)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        if (GrdMatReturn.CurrentCell.ColumnIndex == 5)
                        {
                            Callsearch("DeviationItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturn");
                            FrmV.Show(this);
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

        private bool ChkStockQty()
        {
                bool retchkqty = true;
                double IssueQty, ReturnQty,StockQty,OldQty;
                string JobCatrdNo, FGCode, ItemCode;
                for (int i = 0; i < GrdMatReturn.Rows.Count; i++)
                {

                    StockQty = 0; ReturnQty = 0; OldQty = 0;

                    JobCatrdNo = Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value);
                    FGCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[1].Value);
                    ItemCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[5].Value);
                    IssueQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[8].Value);
                    ReturnQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[9].Value);
                  
                    DataTable DT = new DataTable();
                    DT = BL.SelectMatReturn(TxtLocationCode.Text,TxtLocationCode.Text+""+ TxtIssueNo.Text, JobCatrdNo, FGCode, ItemCode, "", "CheckStock");
                    if (DT.Rows.Count > 0)
                    {
                        if (DT.Rows[0]["IssueQty"] != DBNull.Value)
                        {
                             StockQty = Convert.ToDouble(DT.Rows[0]["IssueQty"]);
                        }
                    }

                     if (StrAction=="Update")
                     {
                       DT.Rows.Clear();
                       DT = BL.SelectMatReturn(TxtLocationCode.Text, TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text, JobCatrdNo, FGCode, ItemCode, "", "OldStock");
                        if (DT.Rows.Count > 0)
                        {
                            if (DT.Rows[0]["ReturnQty"] != DBNull.Value)
                            {
                                OldQty = Convert.ToDouble(DT.Rows[0]["ReturnQty"]);
                            }
                        }
                     }

                     if (ReturnQty > StockQty + OldQty)
                     {
                         MessageBox.Show("Return Quantity Should not be greater than Stock Quantity", SW.strCompanyName);
                         GrdMatReturn.Rows[i].Cells[9].Value = 0;

                         retchkqty = false;
                         break;
                     }
                }
                return retchkqty;
            
        }

        private void LoadReport()
        {
            string com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;
            string ToEmail = "Production@mayaappliances.com";
            string FromEmail = "erp@mayaappliances.com";
            MailMessage mail = new MailMessage();
            SmtpClient SmtpServer = new SmtpClient("smtp.mayaappliances.com");
            string Msg = "Dear" + " " + "" + " " + Environment.NewLine + Environment.NewLine + "Kindly find below Item are Material Return" + Environment.NewLine;
            string Msg2 =  Environment.NewLine+"Material Return No : " + com + Environment.NewLine;
            string Msg1 = Environment.NewLine+ Approveditem;
            string Msg3 = Environment.NewLine + "Thanks and Regards," + Environment.NewLine + "Production Team" + Environment.NewLine + "ISMART.";
            mail = new MailMessage(FromEmail, ToEmail);
            mail.Subject = "MATERIAL RETURN NOTE ";
            mail.Body = Msg + Msg2 +Msg1 + Environment.NewLine + Msg3;
            mail.CC.Add("Venkatesan@mayaappliances.com");
            SmtpServer.Port = 587;
            SmtpServer.Credentials = new System.Net.NetworkCredential("erp@mayaappliances.com", "NEWS@erp");
            SmtpServer.EnableSsl = false;
            SmtpServer.Send(mail);
            MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }
    }        
}
