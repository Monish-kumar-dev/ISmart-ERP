using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmJobOrder : Form
    {
        //Swot code
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        int Count = 0;
        private int fillitem;
        DataTable dt = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
        DataTable DtAllocate2 = new DataTable();

        public FrmJobOrder()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
            this.TxtItemcode.TextChanged += new System.EventHandler(this.TxtItemcode_TextChanged);
        }

        private void FrmJobOrder_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWGridColor(GrdJobOrder);
            SW.SWGridColor(GrdSJobOrderEdit);
            SW.SWGridColor(GrdDepartment);
            SW.SWGridColor(GrdSchDt);
            ChkTentative.Enabled = true ;
            SW.SWRowHeaderNo(GrdJobOrder);
            SW.SWRowHeaderNo(GrdSJobOrderEdit);
            SW.SWRowHeaderNo(GrdDepartment);
            SW.SWRowHeaderNo(GrdSchDt);
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
            SW.SetFunctionalrights("Production", "Production Schedule");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
           // FillGrid();
            FillDepartment();
            TxtLocationCode.Focus();
            TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
            TxtPreparedBy.Text = MdlAuto.StrUserName;

            GrpInnSchedule.Visible = false;
            lblrevreason.Visible = false;
            txtrevreason.Visible = false;
            lblrevman.Visible = false;
            SW1.DatePickerValidation(DTP1);
            //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            CodeGen();
            //CmbScheduleType.Text="FG";

            DtData2.Columns.Add(new DataColumn("JobOrderNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("GrdJobOrderNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ScheduleDate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Quantity", typeof(double)));
            DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {                  
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtJobOrdDate.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtJobOrdDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    _intIncNo = SW.SWGetMaxCode("Tbl_JobOrderHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtJobOrdNo.Text = "PS" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtJobOrdDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = MdlAuto.StrAccYear;
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "CustomerName":

                        if (CmbCustGrp.Checked == true)
                        {
                            SW.SWComSearch("SELECT distinct CustomerGroupCode,CustomerGroupName FROM Tbl_CustomerGroupMaster", "CustomerName", "CustomerGroupCode", "CustomerGroupName", this, "", "Customer Code", "Customer Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        else
                        {
                           // SW.SWComSearch("SELECT distinct CustomerCode,CustomerName FROM Tbl_CustomerHt", "CustomerName", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("SELECT distinct CustomerCode,CustomerName FROM Tbl_CustomerHt where CustomerCode not in (select CustomerCode from Tbl_CustomerGroupMaster) ", "CustomerName", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "JobOrder":
                        if (string.IsNullOrEmpty(TxtSJobOrdNo.Text) && !string.IsNullOrEmpty(TxtSItem.Text))
                        {
                            SW.SWComSearch("select Distinct A.JobOrderNo,JobOrderDt from Tbl_JobOrderHd A,Tbl_JobOrderDt B where A.JobOrderNo = B.JobOrderNo and B.ItemCode = '" + TxtSItem.Text + "' and A.JobOrderDt Between Convert(datetime,'"+TxtFrom.Text+"',103) and Convert(datetime,'"+TxtTo.Text+"',103)", "JobOrder", "JobOrderNo", "JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSJobOrdNo.Text) && !string.IsNullOrEmpty(TxtSItem.Text))
                        {
                            SW.SWComSearch("  select Distinct A.JobOrderNo,JobOrderDt from Tbl_JobOrderHd A,Tbl_JobOrderDt B where A.JobOrderNo = B.JobOrderNo and B.ItemCode = '" + TxtSItem.Text + "' and A.JobOrderNo = '" + TxtSJobOrdNo.Text + "' and A.JobOrderDt Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "JobOrder", "JobOrderNo", "JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select Distinct JobOrderNo,JobOrderDt from Tbl_JobOrderHd where JobOrderDt Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "JobOrder", "JobOrderNo", "JobOrderDt", this, "where", "Production Schedule No", "Production Schedule Date", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "InspBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "InspBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "AppBy":
                        if (TxtJobOrdNo.Text != "")
                        {
                            SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "AppBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Location":
                       /// String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        String StrSql = "SELECT distinct A.LocationCode,a.LocationName FROM  Tbl_Location a";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "a.LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Customer":
                        String StrSql1 = "SELECT distinct CustomerCode,CustomerName FROM Tbl_CustomerHt";
                        SW.SWComSearch(StrSql1, "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Itemcode":
                         String StrSqlitem ="";

                         if (ChkTentative.Checked == false)
                         {
                             if (CmbCustGrp.Checked == true)
                             {
                                 if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text == "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b,Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and a.CustomerCode=h.CustomerCode and LocationCode= '" + TxtLocationCode.Text + "' and h.CustomerGroupCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b,Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and a.CustomerCode=h.CustomerCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text == "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b,Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and a.CustomerCode=h.CustomerCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b,Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and a.CustomerCode=h.CustomerCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct PartCode,PartName,customerpartno FROM VIW_BOMScheduleReport a inner join tbl_itemhd b  on a.PartCode=b.itemcode inner join  Tbl_CustomerGroupMaster h on a.CustomerCode=h.CustomerCode where LocationCode= '" + TxtLocationCode.Text + "' and SchYear='" + TxtYear.Text + "' and SchMonth='" + CmbMonth.Text + "'and CustomerGroupCode='" + TxtCustomerName.Text + "'";

                                 }
                                 else
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b,Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and a.CustomerCode=h.CustomerCode";
                                 }
                             }
                             else
                             {
                                 if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text == "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text == "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     //StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup='FG'";
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     //StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                                     StrSqlitem = "SELECT distinct PartCode,PartName,customerpartno FROM VIW_BOMScheduleReport a inner join tbl_itemhd b on a.PartCode=b.itemcode where LocationCode= '" + TxtLocationCode.Text + "' and SchYear='" + TxtYear.Text + "' and SchMonth='" + CmbMonth.Text + "'and CustomerCode='" + TxtCustomerName.Text + "'";

                                 }
                                 else
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode";
                                 }
                             }
                         }
                         else
                         {
                             if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text == "" && TxtYear.Text == "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text == "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text == "" && TxtYear.Text != "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text != "")
                             {
                                 //StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup='FG'";
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text != "" && TxtYear.Text != "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode";
                             }
                         }
                         SW.SWComSearch(StrSqlitem, "Itemcode", "a.PartCode", "a.PartName", this, "where", "Item Code", "Item Name", "ASC", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                        break;


                    case "FGItemcode":
                         //String StrSqlitem ="";

                         if (ChkTentative.Checked == false)
                         {
                             if (CmbCustGrp.Checked == true)
                             {
                                 if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text == "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b,Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode  and maingroup ='fg' and a.CustomerCode=h.CustomerCode  and h.CustomerGroupCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b, Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and maingroup ='fg' and a.CustomerCode=h.CustomerCode and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text == "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b, Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and maingroup ='fg' and a.CustomerCode=h.CustomerCode and a.SchYear='" + TxtYear.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b, Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and maingroup ='fg'  and a.CustomerCode=h.CustomerCode and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct PartCode,PartName,customerpartno FROM VIW_BOMScheduleReport a inner join tbl_itemhd b on a.PartCode=b.itemcode inner join Tbl_CustomerGroupMaster h on a.CustomerCode=h.CustomerCode where  maingroup ='fg' and  SchYear='" + TxtYear.Text + "' and SchMonth='" + CmbMonth.Text + "'and h.CustomerGroupCode='" + TxtCustomerName.Text + "'";

                                 }
                                 else
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b, Tbl_CustomerGroupMaster h where a.PartCode=b.ItemCode and a.CustomerCode=h.CustomerCode";
                                 }
                             }
                             else
                             {

                                 if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text == "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode  and maingroup ='fg' and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text == "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and maingroup ='fg'  and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text == "" && TxtYear.Text != "")
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and maingroup ='fg'  and a.SchYear='" + TxtYear.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     //StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup='FG'";
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and maingroup ='fg'  and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                                 }
                                 else if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text != "" && TxtYear.Text != "")
                                 {
                                     ////StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                                     StrSqlitem = "SELECT distinct PartCode,PartName,customerpartno FROM VIW_BOMScheduleReport a inner join tbl_itemhd b on a.PartCode=b.itemcode where  maingroup ='fg' and  SchYear='" + TxtYear.Text + "' and SchMonth='" + CmbMonth.Text + "'and CustomerCode='" + TxtCustomerName.Text + "'";
                                     //StrSqlitem = "SELECT distinct a.Itemcode ,b.ItemName,customerpartno FROM VIW_BOMScheduleReport a inner join tbl_itemhd b on a.itemcode=b.itemcode where   a.itemcode like '%fg%' and  SchYear='" + TxtYear.Text + "' and SchMonth='" + CmbMonth.Text + "'and CustomerCode='" + TxtCustomerName.Text + "'";

                                 }
                                 else
                                 {
                                     StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode";
                                 }
                             }
                         }
                         else
                         {
                             if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text == "" && TxtYear.Text == "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and maingroup ='fg'  and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text == "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and maingroup ='fg'  and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text == "" && TxtYear.Text != "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode  and maingroup ='fg'  and a.SchYear='" + TxtYear.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text == "" && CmbMonth.Text != "" && TxtYear.Text != "")
                             {
                                 //StrSqlitem = "SELECT distinct a.PartCode,a.PartName ,b.CustomerPartNo FROM ViwpendingitemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and LocationCode= '" + TxtLocationCode.Text + "' and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup='FG'";
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode and maingroup ='fg'  and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else if (TxtLocationCode.Text != "" && TxtCustomerName.Text != "" && CmbMonth.Text != "" && TxtYear.Text != "")
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode  and maingroup ='fg'  and a.SchYear='" + TxtYear.Text + "' and a.SchMonth='" + CmbMonth.Text + "'and a.CustomerCode='" + TxtCustomerName.Text + "'and b.MainGroup in('FG','CP')";
                             }
                             else
                             {
                                 StrSqlitem = "SELECT distinct a.PartCode,a.PartName,b.CustomerPartNo FROM ViwpendingTenditemPrdshd a, Tbl_ItemHd b where a.PartCode=b.ItemCode";
                             }
                         }
                         SW.SWComSearch(StrSqlitem, "FGItemcode", "a.PartCode", "a.PartName", this, "where", "Item Code", "Item Name", "ASC", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Item":
                        if (TxtJobOrdNo.Text != "")
                        {
                            // String query = "select distinct A.ItemCode,A.ItemName,A.SubGroup,B.SubGroupName,A.ReLevelQty,A.UOM from ViwItemApprovals A,Tbl_ItemSubGroup B where A.MainGroup in('FG') and A.SubGroup = B.SubGroupCode and a.ItemCode in(select distinct ItemCode  from Tbl_BOMApproval)";
                            string query = "";
                            //if (CmbScheduleType.Text == "FG")
                            //{
                            //    query = "select distinct  A.ItemCode,A.ItemName,A.SubGroup,B.SubGroupName,A.ReLevelQty,A.UOM  from Tbl_ItemHd a,Tbl_ItemSubGroup B  where A.SubGroup = B.SubGroupCode and  a.RevNo in(select  max(RevNo) from Tbl_ItemHd where MainCode=a.MainCode) and a.ItemCode in(select distinct ItemCode from Tbl_BOMApproval) and a.ItemCode in(select distinct ItemCode from Tbl_FlowProApproval)";
                            //}
                            //else
                            //{
                            query = "select distinct  A.ItemCode,A.ItemName,A.SubGroup,B.SubGroupName,A.ReLevelQty,A.UOM,a.CustomerPartNo  from Tbl_ItemHd a,Tbl_ItemSubGroup B  where A.SubGroup = B.SubGroupCode and a.ItemCode not like 'FG%' and  a.RevNo in(select  max(RevNo) from Tbl_ItemHd where MainCode=a.MainCode) and a.ItemCode in(select distinct ItemCode from Tbl_BOMApproval) and a.ItemCode in(select distinct ItemCode from Tbl_FlowProApproval)";
                            //}
                            SW.SWComSearch(query, "Item", "A.ItemCode", "A.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SubGroup", "SubGroup Code", "B.SubGroupName", "SubGroup Name", "A.ReLevelQty", "Quantity", "A.UOM", "UOM", "a.CustomerPartNo", "Customer Part No", "", 0, "");
                        }
                        break;
                    case "ProdItem":
                        if (!string.IsNullOrEmpty(TxtSJobOrdNo.Text))
                        {
                            String query = "SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_JobOrderDt A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.JobOrderNo ='" + TxtSJobOrdNo.Text + "'";
                            SW.SWComSearch(query, "ProdItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            String query = "SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_JobOrderDt A,Tbl_ItemHd B where A.ItemCode = B.ItemCode";
                            SW.SWComSearch(query, "ProdItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");

                        }
                        break;
                    case "JCCalendar":
                        SW.SWComSearch("select distinct JcNo,FromDate,ToDate,NoOfDays from Tbl_JcCalendar where AccYear= '" + MdlAuto.StrAccYear + "' and  JcNo not in (select distinct JcNo from Tbl_JobOrderHd where ScheduleType='"+CmbScheduleType.Text+"' and AccYear='"+MdlAuto.StrAccYear+"')", "JCCalendar", "JcNo", "FromDate", this, "", "JC No", "From Date", "Asc", "ToDate", "To Date", "NoOfDays", "No Of Days", "", "", "", "", "", "", "", 0, "");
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
                    case "JobOrder":
                        TxtSJobOrdNo.Text = FrmView.listvar;
                       break;

                    case "CustomerName":
                       TxtCustomerName.Text = FrmView.listvar;
                       TxtCustomerCode.Text = FrmView.ListSubVar;
                       break;
                    case "Itemcode":
                       //TxtCustomerCode.Text = FrmView.listvar;
                       TxtItemcode.Text = FrmView.listvar;
                       SearchAndHighlightItemCode();
                       break;
                    case "FGItemcode":
                       //TxtCustomerCode.Text = FrmView.listvar;
                       TxtFGItemcode.Text = FrmView.listvar;
                      // SearchAndHighlightItemCode1();
                       break;
                    case "InspBy":
                       TxtPrebyCode.Text = FrmView.listvar;
                        TxtPreparedBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "AppBy":
                        TxtApprbyCode.Text = FrmView.listvar;
                        TxtAppBy.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                        TxtJCNo.Focus();
                        break;

                    case "ProdItem":
                        TxtSItem.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.ListSubVar;
                        
                        break;

                    case "Customer":
                        int RowCount = GrdJobOrder.RowCount;
                        if ((GrdJobOrder.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdJobOrder.RowCount;
                            GrdJobOrder.Rows.Add();
                            GrdJobOrder.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdJobOrder.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            GrdJobOrder.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdJobOrder.CurrentCell = GrdJobOrder.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            GrdJobOrder.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdJobOrder.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            GrdJobOrder.CurrentRow.Cells[3].Selected = true;
                            GrdJobOrder.CurrentCell = GrdJobOrder.CurrentRow.Cells[3];
                        }
                        break;

                    case "Item":
                        RowCount = GrdJobOrder.RowCount;
                        if ((GrdJobOrder.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdJobOrder,FrmView.listvar,3))
                            {
                                RowCount = GrdJobOrder.RowCount;
                                GrdJobOrder.Rows.Add();
                                GrdJobOrder.Rows[RowCount - 1].Cells[3].Value = FrmView.listvar;
                                GrdJobOrder.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                                GrdJobOrder.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar1;
                                GrdJobOrder.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdJobOrder.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdJobOrder.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar4;
                                GrdJobOrder.Rows[RowCount - 1].Cells[8].Selected = true;
                                GrdJobOrder.CurrentCell = GrdJobOrder.Rows[RowCount - 1].Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdJobOrder, FrmView.listvar, 3))
                            {
                                GrdJobOrder.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GrdJobOrder.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                                GrdJobOrder.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                                GrdJobOrder.CurrentRow.Cells[7].Value = FrmView.ListSubVar2;
                                GrdJobOrder.CurrentRow.Cells[8].Value = FrmView.ListSubVar3;
                                GrdJobOrder.CurrentRow.Cells[9].Value = FrmView.ListSubVar4;
                                GrdJobOrder.CurrentRow.Cells[8].Selected = true;
                                GrdJobOrder.CurrentCell = GrdJobOrder.CurrentRow.Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "JCCalendar":
                        TxtJCNo.Text = FrmView.listvar;
                        TxtJcFfrmDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtJCToDt.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                        GrdJobOrder.Focus();
                        break;
                }
            }
            catch (Exception ex)
            {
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
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com = TxtLocationCode.Text + TxtJobOrdNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("JobOrderNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("GrdJobOrderNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SubGroupCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("TargetFromDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("TargetToDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Line", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdJobOrder.RowCount - 1; i++)
            {
                if (Convert.ToBoolean(GrdJobOrder.Rows[i].Cells[13].Value) == true)
                {
                    DRow = DtData.NewRow();
                    DRow["JobOrderNo"] = Convert.ToString(com);
                    DRow["GrdJobOrderNo"] = Convert.ToString(TxtLocationCode.Text + GrdJobOrder.Rows[i].Cells[0].Value);
                    DRow["CustomerCode"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[1].Value);
                    DRow["ItemCode"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[3].Value);
                    DRow["SubGroupCode"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[6].Value);
                    DRow["Quantity"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[8].Value);
                    DRow["UOM"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[9].Value);
                    DRow["TargetFromDate"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[10].Value);
                    DRow["TargetToDate"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[11].Value);
                    DRow["Line"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[12].Value);
                    DRow["Remarks"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[14].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }              
            }

            if (DtData.Rows.Count <= 0)
            {
                MessageBox.Show("Atleast Select One Record");
                return;
            }
            
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("JobOrderNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Applicable", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < GrdDepartment.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["JobOrderNo"] = Convert.ToString(com);
                DRow1["DepartmentCode"] = Convert.ToString(GrdDepartment.Rows[i].Cells[0].Value);

                string ApplicableVal = "0";

                if (Convert.ToBoolean(GrdDepartment.Rows[i].Cells[2].Value) == true)
                {
                    ApplicableVal = "1";
                }
                else
                {
                    ApplicableVal = "0";
                }

                DRow1["Applicable"] = ApplicableVal;
                DRow1["SINO"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DtAllocate2 = DtData2;

            int RevisionNo;
            if (ChkRev.Checked == true)
            {
                RevisionNo = 1;
            }
            else
            {
                RevisionNo = 0;
            }

            int CheckGroup;
            if (CmbCustGrp.Checked == true)
            {
                CheckGroup = 1;
            }
            else
            {
                CheckGroup = 0;
            }

            String Tentative = "";
            if (ChkTentative.Checked == true)
            {
                Tentative = "1";
            }
            else if (ChkTentative.Checked == true)
            {
                Tentative = "0";
            }

            String IncCode = Convert.ToString(TxtJobOrdNo.Text).Substring(2);

            dt = BL.JobOrder(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtJobOrdDate.Text, TxtRemarks.Text, TxtPreparedBy.Text,
            TxtAppBy.Text, TxtFormNo.Text, IncCode, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, DtAllocate1, txtJobOrdRev.Text, RevisionNo, txtRevDt.Text, TxtJCNo.Text, TxtJcFfrmDt.Text, TxtJCToDt.Text,
            txtrevreason.Text, CmbScheduleType.Text, CmbMonth.Text, TxtYear.Text, DtAllocate2,Convert.ToInt16(ChkCarryForward.Checked),
            Convert.ToInt16(ChkClose.Checked), Tentative, TxtCustomerName.Text, TxtItemcode.Text, TxtFGItemcode.Text, CheckGroup);

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                GrdSchDt.Rows.Clear();
                GrdDepartment.Rows.Clear();
                GrdJobOrder.Rows.Clear();
                ChkRev.Visible = false;
                ChkClose.Visible = false;
                SW.SetFunctionalrights("Production", "Production Schedule");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                FillGrid();
                CmbScheduleType.SelectedIndex = -1;
                FillDepartment();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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
                    ChkRevQty();
                    if (ChkRev.Checked == false)
                    {
                        if (check() == true)
                        {
                            MessageBox.Show("Please click the Revision", SW.strCompanyName);
                            return;
                        }
                    }
                    if (ChkRev.Checked == true)
                    {
                        if (txtrevreason.Text.TrimStart()=="")
                        {
                            MessageBox.Show("Revision Reason Should not be Empty",SW.strCompanyName);
                            txtrevreason.Focus();
                            return;
                        }
                    }
                    //String GrdProdSchNo = SW.SWGet_Name("GrdJobOrderNo", "Tbl_JobOrderDt", "JobOrderNo", Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                    //if (SW.ChkReverseData("This Production Schedule No", "Tbl_JobCard", "JobOrderNo", GrdProdSchNo, "", "", "Job Card"))
                    //{
                    //    StrAction = "Update";
                    //}
                    //else
                    //{
                    //    return;
                    //}
                }
                if (TxtJobOrdNo.Text == "")
                {
                    MessageBox.Show("JobOrder No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtJobOrdNo.Focus();
                }
                
                else
                {
                    //if (SW.SWGridValidate(GrdJobOrder))
                    //{
                        for (int i = 0; i < GrdJobOrder.RowCount - 1; i++)
                        {
                            Count = 0;
                            for (int j = 0; j < GrdJobOrder.ColumnCount; j++)
                            {
                                if (Convert.ToString(GrdJobOrder.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdJobOrder.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdJobOrder.Rows[i].Cells[j].Value) == "" || Convert.ToString(GrdJobOrder.Rows[i].Cells[j].Value) == "")
                                {
                                    Count++;
                                    if (GrdJobOrder.ColumnCount == Count)
                                    {
                                        MessageBox.Show("Empty Row should not allow", SW.strCompanyName);
                                        GrdJobOrder.Focus();
                                        GrdJobOrder.Rows[i].Cells[0].Selected = true;
                                        GrdJobOrder.CurrentCell = GrdJobOrder.Rows[i].Cells[0];
                                        return;
                                    }

                                }
                            }
                        }
                        if (SW.ValidateForm(this))
                        {
                            if (StrAction == "Update")
                            {
                                if (SW.ChkReverseData("Moved To JobCard", "Tbl_JobCard", "JobOrderNo", Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value), "", "", ""))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }
                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }
                        }
                    //}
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
                SW.SetFunctionalrights("Production", "Production Schedule");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdDepartment.Rows.Clear();
                    GrdJobOrder.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    ChkRev.Visible = false;
                    ChkClose.Visible = false;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    FillDepartment();
                    TxtLocationCode.Focus();
                    TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbScheduleType.SelectedIndex = -1;
                    ChkTentative.Enabled = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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
                SW.VisibleF1Hlp(LblS1, LblHp, 0);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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
                LblHp.Visible = false;
                CodeGen();
                FillDepartment();
            }
        }

        private void FillDepartment()
        {
            try
            {
                GrdDepartment.Rows.Clear();
                dt = BL.SelectJobOrder("", "FillDepartment", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdDepartment.Rows.Add();
                        GrdDepartment.Rows[i].Cells[0].Value = dt.Rows[i]["DepartmentCode"].ToString();
                        GrdDepartment.Rows[i].Cells[1].Value = dt.Rows[i]["DepartmentName"].ToString();
                        GrdDepartment.Rows[i].Cells[2].Value = false;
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

        public void DisplayDeptTable(String JobOrderNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectJobOrder(JobOrderNo, "DepartmentDt", "", "","");
            GrdDepartment.Rows.Clear();
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdDepartment.Rows.Add();
                    GrdDepartment.Rows[i].Cells[0].Value = dt.Rows[i]["DepartmentCode"].ToString();
                    GrdDepartment.Rows[i].Cells[1].Value = dt.Rows[i]["DepartmentName"].ToString();
                    if (Convert.ToInt32(dt.Rows[i]["Applicable"]) == 1)
                    {
                        GrdDepartment.Rows[i].Cells[2].Value = true;
                    }
                    else
                    {
                        GrdDepartment.Rows[i].Cells[2].Value = false;
                    }
                }
            }
        }

        public void DisplayInner(String JobOrderNo, string FlagType)
        {
            try
            {
                GrdSchDt.Rows.Clear();
                string com = TxtLocationCode.Text + TxtJobOrdNo.Text + "/" + TxtAccYear.Text;
                DtData2 = BL.SelectJobOrder(JobOrderNo, FlagType, "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String JobOrderNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectJobOrder(JobOrderNo, "SelectHd", "", "",MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                if (Convert.ToString(dt.Rows[0]["JobOrderDt"]) == "")
                {
                    TxtJobOrdDate.Text = "";
                }
                else
                {
                    TxtJobOrdDate.Text = (Convert.ToDateTime(dt.Rows[0]["JobOrderDt"]).ToString("dd/MM/yyyy"));
                }
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                //TxtPrebyCode.Text = dt.Rows[0]["Preparedby"].ToString();
                TxtPreparedBy.Text = dt.Rows[0]["Preparedby"].ToString();
                TxtApprbyCode.Text = dt.Rows[0]["Approvedby"].ToString();
                TxtAppBy.Text = dt.Rows[0]["Approvedby"].ToString();
                TxtFormNo.Text = dt.Rows[0]["FormNo"].ToString();
                DataTable DTREv = BL.SelectJobOrder(JobOrderNo, "RevNo", "", "", "");
                txtJobOrdRev.Text = DTREv.Rows[0][0].ToString();
                TxtJCNo.Text = dt.Rows[0]["JCNo"].ToString();
                CmbScheduleType.Text = dt.Rows[0]["ScheduleType"].ToString();
                //TxtJcFfrmDt.Text = Convert.ToDateTime(dt.Rows[0]["JCFromDt"]).ToString("dd/MM/yyyy");
                //TxtJCToDt.Text = Convert.ToDateTime(dt.Rows[0]["JCToDt"]).ToString("dd/MM/yyyy");
                CmbMonth.Text = dt.Rows[0]["SchMonth"].ToString();
                TxtYear.Text = dt.Rows[0]["SchYear"].ToString();
                TxtItemcode.Text = dt.Rows[0]["Itemcode"].ToString();
                //TxtCustomerName.Text = dt.Rows[0]["CustomerName"].ToString();
                //TxtCustomerCode.Text = SW.SWGet_Name("CustomerName", "Tbl_customerht", "CustomerCode", dt.Rows[0]["CustomerName"].ToString());
                if (Convert.ToString(dt.Rows[0]["CarryForward"].ToString()) != "")
                {
                    if (Convert.ToString(dt.Rows[0]["CarryForward"].ToString()) == "1")
                    {
                        ChkCarryForward.Checked = true;
                    }
                    else
                    {
                        ChkCarryForward.Checked = false;
                    }
                }
                else
                {
                    ChkCarryForward.Checked = false;
                }

                if (Convert.ToString(dt.Rows[0]["CheckGroup"].ToString()) != "")
                {
                    if (Convert.ToString(dt.Rows[0]["CheckGroup"].ToString()) == "1")
                    {
                        CmbCustGrp.Checked = true;
                    }
                    else
                    {
                        CmbCustGrp.Checked = false;
                    }
                }
                else
                {
                    CmbCustGrp.Checked = false;
                }

                CmbCustGrp.Enabled = false;

                if (CmbCustGrp.Checked == true)
                {
                TxtCustomerName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtCustomerCode.Text = SW.SWGet_Name("CustomerGroupName", "Tbl_CustomerGroupMaster", "CustomerGroupCode", dt.Rows[0]["CustomerName"].ToString());
                }
                else
                {
                     TxtCustomerName.Text = dt.Rows[0]["CustomerName"].ToString();
                TxtCustomerCode.Text = SW.SWGet_Name("CustomerName", "Tbl_customerht", "CustomerCode", dt.Rows[0]["CustomerName"].ToString());
             
                }


                if (Convert.ToString(dt.Rows[0]["pClose"].ToString()) != "")
                {
                    if (Convert.ToString(dt.Rows[0]["pClose"].ToString()) == "1")
                    {
                        ChkClose.Checked = true;
                    }
                    else
                    {
                        ChkClose.Checked = false;
                    }
                }
                else
                {
                    ChkClose.Checked = false;
                }
                if (Convert.ToString(dt.Rows[0]["Tentative"].ToString()) != "")
                {
                    if (Convert.ToString(dt.Rows[0]["Tentative"].ToString()) == "1")
                    {

                        ChkTentative.Checked = true;
                    }
                    else
                    {
                        ChkTentative.Checked = false;
                    }
                }
                else
                {
                    ChkTentative.Checked = false;
                }
            }
            ChkTentative.Enabled = false;
        }

        public void DisplayDtTable(String JobOrderNo)
        {
            DataTable dt = new DataTable();
            GrdJobOrder.Rows.Clear();
            dt = BL.SelectJobOrder(JobOrderNo, "SelectDt", "", "","");
            fillitem = dt.Rows.Count;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdJobOrder.Rows.Add();
                    GrdJobOrder.Rows[i].Cells[0].Value = dt.Rows[i]["GrdJobOrderNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                    GrdJobOrder.Rows[i].Cells[1].Value = dt.Rows[i]["CustomerCode"].ToString();
                    GrdJobOrder.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(GrdJobOrder.Rows[i].Cells[1].Value));
                    GrdJobOrder.Rows[i].Cells[3].Value = dt.Rows[i]["ItemCode"].ToString();
                    GrdJobOrder.Rows[i].Cells[4].Value = dt.Rows[i]["ItemName"].ToString();
                    GrdJobOrder.Rows[i].Cells[5].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    GrdJobOrder.Rows[i].Cells[6].Value = dt.Rows[i]["SubGroupCode"].ToString();
                    GrdJobOrder.Rows[i].Cells[7].Value =  dt.Rows[i]["SubGroupName"].ToString();
                    GrdJobOrder.Rows[i].Cells[8].Value = dt.Rows[i]["Quantity"].ToString();
                    GrdJobOrder.Rows[i].Cells[9].Value = dt.Rows[i]["UOM"].ToString();
                    if (Convert.ToString(dt.Rows[i]["TargetFromDate"]) == "")
                    {
                        GrdJobOrder.Rows[i].Cells[10].Value = "";
                    }
                    else
                    {
                        GrdJobOrder.Rows[i].Cells[10].Value = (Convert.ToDateTime(dt.Rows[i]["TargetFromDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[i]["TargetToDate"]) == "")
                    {
                        GrdJobOrder.Rows[i].Cells[11].Value = "";
                    }
                    else
                    {
                        GrdJobOrder.Rows[i].Cells[11].Value = (Convert.ToDateTime(dt.Rows[i]["TargetToDate"]).ToString("dd/MM/yyyy"));
                    }
                    GrdJobOrder.Rows[i].Cells[12].Value = dt.Rows[i]["Line"].ToString();
                    GrdJobOrder.Rows[i].Cells[14].Value = dt.Rows[i]["Remarks"].ToString();
                    GrdJobOrder.Rows[i].Cells[13].Value=1;
                    
                }
            }
        }

        private void GrdSJobOrderEdit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value) != "")
                {
                    if (GrdSJobOrderEdit.CurrentCell.ColumnIndex == 0)
                    {
                        SW.SetFunctionalrights("Production", "Production Schedule");
                        //FrmJobOrder_Activated("",e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[4].Value);
                        TxtLocationName.Text = Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[5].Value);
                        string sp = (Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtJobOrdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1].ToString();
                        DisplayHeaderTable(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value));
                        DisplayDtTable(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value));
                        DisplayDeptTable(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value));
                        DisplayInner(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value), "SelectDtInner");
                        TbJobOrder.SelectedTab = Add;
                        ChkRev.Visible = true;
                        ChkClose.Visible = true;
                        TxtJobOrdNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSJobOrderEdit.CurrentCell.ColumnIndex == 1)
                    {
                        SW.SetFunctionalrights("Production", "Production Schedule");
                        SW.SWFormButtonStatus(this, "Delete");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        //DataTable CheckDtData = new DataTable();
                        //CheckDtData = BL.SelectJobOrder(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value), "", "", "", "");
                        if (check() == true)
                        {
                            MessageBox.Show("This Production Schedule No"+ GrdSJobOrderEdit.CurrentRow.Cells[2].Value+" moved to jobcard", CompanyName);
                            return;
                        }
                        //String GrdProdSchNo = SW.SWGet_Name("GrdJobOrderNo","Tbl_JobOrderDt","JobOrderNo",Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                        //if (SW.ChkReverseData("This Production Schedule No", "Tbl_JobCard", "JobOrderNo", GrdProdSchNo, "", "", "Job Card"))
                        //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectJobOrder(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value), "Delete", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    TxtSJobOrdNo.Clear();
                                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                                    SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid();
                            }
                            SW.SWRowHeaderNo(GrdSJobOrderEdit);
                       // }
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

        private void GrdSJobOrderEdit_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSJobOrderEdit);
        }

        private void GrdSJobOrderEdit_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSJobOrderEdit);
        }

        private void FillGrid()
        {
            //GrdSJobOrderEdit.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectJobOrder("", "FillGrid", "", "",MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                GrdSJobOrderEdit.DataSource = dt;
                SW.SWRowHeaderNo(GrdSJobOrderEdit);
            }
            else
            {
                GrdSJobOrderEdit.DataSource = dt;
                GrdSJobOrderEdit.Refresh();
            }
               /* for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSJobOrderEdit.Rows.Add();
                    GrdSJobOrderEdit.Rows[i].Cells[0].Value = dt.Rows[i]["JobOrderNo"].ToString();
                    GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                    GrdSJobOrderEdit.Rows[i].Cells[2].Value = dt.Rows[i]["LocationCode"].ToString();
                    GrdSJobOrderEdit.Rows[i].Cells[3].Value = dt.Rows[i]["LocationName"].ToString();
                    GrdSJobOrderEdit.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
                }*/
            
        }

        private void FillGrid1()
        {
            //GrdSJobOrderEdit.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectJobOrder("", "FillGrid1", "", "", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                GrdSJobOrderEdit.DataSource = dt;
                SW.SWRowHeaderNo(GrdSJobOrderEdit);
            }
            else
            {
                GrdSJobOrderEdit.DataSource = dt;
                GrdSJobOrderEdit.Refresh();
            }
                /* for (int i = 0; i < dt.Rows.Count; i++)
                 {
                     GrdSJobOrderEdit.Rows.Add();
                     GrdSJobOrderEdit.Rows[i].Cells[0].Value = dt.Rows[i]["JobOrderNo"].ToString();
                     GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                     GrdSJobOrderEdit.Rows[i].Cells[2].Value = dt.Rows[i]["LocationCode"].ToString();
                     GrdSJobOrderEdit.Rows[i].Cells[3].Value = dt.Rows[i]["LocationName"].ToString();
                     GrdSJobOrderEdit.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
                 }*/
            
        }

        private void TxtSJobOrdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobOrder");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobOrdNo_Enter(object sender, EventArgs e)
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

        private void TxtSJobOrdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("JobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtSJobOrdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobOrdNo_Leave(object sender, EventArgs e)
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

        private void TxtSJobOrdNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSJobOrdNo.Text != "")
                {
                    //GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectJobOrder(TxtSJobOrdNo.Text, "JobOrdNo", "", "", MdlAuto.StrAccYear);
                    if (dt.Rows.Count > 0)
                    {
                        GrdSJobOrderEdit.DataSource = dt;
                        SW.SWRowHeaderNo(GrdSJobOrderEdit);
                       /* for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSJobOrderEdit.Rows.Add();
                            GrdSJobOrderEdit.Rows[i].Cells[0].Value = dt.Rows[i]["JobOrderNo"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                            GrdSJobOrderEdit.Rows[i].Cells[2].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[3].Value = dt.Rows[i]["LocationName"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
                        }*/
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

        private void TxtJobOrdDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWDate(keyascii, TxtJobOrdDate);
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

                e.Handled = true;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrdDate_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(LblS3, lbldate1, 0);
                //lbldate1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobOrdDate_Leave(object sender, EventArgs e)
        {
            try
            {
                //lbldate1.Visible = false;
                if (TxtJobOrdDate.Text.Length < 10)
                {
                    SW.IsDate(TxtJobOrdDate.Text);
                    TxtJobOrdDate.Clear();
                }
                else
                {
                    if (SW1.ValidateLeafYear(TxtJobOrdDate) == false)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtJobOrdDate.Text).ToString("MM/dd/yyyy")) == false)
                        {
                           MessageBox.Show("Jobcard Date Should be Within the Accounting Year", SW.strCompanyName);
                           TxtJobOrdDate.Clear();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                //TxtJobOrdDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobOrder_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtJobOrdNo.Text != "")
                    {
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                            FrmV.Show(this);
                        }
                    }
                }
                else
                {
                    if (check() == true)
                    {
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                        {
                            if (GrdJobOrder.CurrentRow.Index > fillitem - 1)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                FrmV.ShowDialog(this);
                            }
                        }
                    }
                    else
                    {
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                        {
                               Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                FrmV.ShowDialog(this);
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

        private void GrdCodeGen()
        {
            try
            {
                if (TxtJobOrdNo.Text != "")
                {
                    if (GrdJobOrder.CurrentCell.ColumnIndex == 0 || GrdJobOrder.CurrentCell.ColumnIndex == 1)
                    {
                        if (GrdJobOrder.RowCount > 0)
                        {
                            for (int i = 0; i < GrdJobOrder.RowCount; i++)
                            {
                                GrdJobOrder.Rows[i].Cells[0].Value = TxtJobOrdNo.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccYear.Text;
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

        private void GrdJobOrder_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCodeGen();
                if (GrdJobOrder.CurrentCell.ColumnIndex == 1 || GrdJobOrder.CurrentCell.ColumnIndex == 3)
                {
                    LblHelp1.Visible = true;
                    //GrdCodeGen();
                }
                else
                {
                    LblHelp1.Visible = false;
                }
                if (GrdJobOrder.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }

                if (GrdJobOrder.CurrentCell.ColumnIndex == 7 || GrdJobOrder.CurrentCell.ColumnIndex == 8 || GrdJobOrder.CurrentCell.ColumnIndex == 9)
                {
                    ChkRevQty();
                }
                
                
                if (GrdJobOrder.CurrentCell.ColumnIndex == 11)
                {
                    if ((GrdJobOrder.CurrentRow.Cells[9].Value == null) || (GrdJobOrder.CurrentRow.Cells[10].Value == null))
                    {
                        MessageBox.Show("Date Should not empty", SW.strCompanyName, MessageBoxButtons.OK); 
                    }
                    else
                    {
                        if (string.IsNullOrEmpty(GrdJobOrder.CurrentRow.Cells[9].Value.ToString())
                        || string.IsNullOrEmpty(GrdJobOrder.CurrentRow.Cells[10].Value.ToString()))
                        {
                           
                        }
                        else
                        {
                            //if (SW.EntryDtChk("Target To Date", Convert.ToDateTime(GrdJobOrder.CurrentRow.Cells[9].Value), Convert.ToDateTime(GrdJobOrder.CurrentRow.Cells[10].Value), "Target From Date") == false)
                            //{
                            //    GrdJobOrder.CurrentRow.Cells[10].Value = "";
                            //    GrdJobOrder.CurrentRow.Cells[10].Selected = true;
                            //}

                        }
                    }
                
                       
                    }
                
                LblInnRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdJobOrder_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJobOrder.CurrentCell.ColumnIndex == 1 || GrdJobOrder.CurrentCell.ColumnIndex == 3)
                {
                    LblHelp1.Visible = false;
                }

                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobOrder_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    GrdCodeGen();
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {

                        if (TxtJobOrdNo.Text != "")
                        {
                            if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                            {
                                Callsearch("Customer");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                FrmV.Show(this);
                            }
                            if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                FrmV.Show(this);
                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                            }
                        }
                    }
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWGridLastColRowGen(GrdJobOrder, 0, 13);
                    }
                    else if (e.KeyCode == Keys.F2)
                    {
                        SW.STRowDelete(GrdJobOrder);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdJobOrder.Rows.Insert(GrdJobOrder.CurrentRow.Index, DataGrid);
                    }
                }
                 if (BtnSubmit.Text == "&Update")
                {
                    if (check() == true)
                      {
                        if (GrdJobOrder.CurrentRow.Index > fillitem - 1)
                        {

                            GrdCodeGen();
                            int keyCode = (int)Keys.F1;

                            if ((int)e.KeyCode == keyCode)
                            {

                                if (TxtJobOrdNo.Text != "")
                                {
                                    if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                                    {
                                        Callsearch("Customer");
                                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                        FrmV.Show(this);
                                    }
                                    if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                                    {
                                        Callsearch("Item");
                                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                        FrmV.Show(this);
                                    }
                                    else
                                    {
                                        e.SuppressKeyPress = false;
                                    }
                                }
                            }
                            if (e.KeyCode == Keys.Enter)
                            {
                                e.SuppressKeyPress = true;
                                SW.SWGridLastColRowGen(GrdJobOrder, 0, 13);
                            }
                            else if (e.KeyCode == Keys.F2)
                            {
                                SW.STRowDelete(GrdJobOrder);
                            }
                            else if (e.KeyCode == Keys.F3)
                            {
                                DataGridViewRow DataGrid = new DataGridViewRow();
                                GrdJobOrder.Rows.Insert(GrdJobOrder.CurrentRow.Index, DataGrid);
                            }
                        }
                    }
                    else
                    {
                        GrdCodeGen();
                        int keyCode = (int)Keys.F1;

                        if ((int)e.KeyCode == keyCode)
                        {

                            if (TxtJobOrdNo.Text != "")
                            {
                                if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                                {
                                    Callsearch("Customer");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                    FrmV.Show(this);
                                }
                                if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                                {
                                    Callsearch("Item");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    e.SuppressKeyPress = false;
                                }
                            }
                        }
                        if (e.KeyCode == Keys.Enter)
                        {
                            e.SuppressKeyPress = true;
                            SW.SWGridLastColRowGen(GrdJobOrder, 0, 13);
                        }
                        else if (e.KeyCode == Keys.F2)
                        {
                            SW.STRowDelete(GrdJobOrder);
                        }
                        else if (e.KeyCode == Keys.F3)
                        {
                            DataGridViewRow DataGrid = new DataGridViewRow();
                            GrdJobOrder.Rows.Insert(GrdJobOrder.CurrentRow.Index, DataGrid);
                        }
                    }
                   
                }

            SW.SWRowHeaderNo(GrdJobOrder);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

       private void GrdJobOrder_KeyPress(object sender, KeyPressEventArgs e)
           {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtJobOrdNo.Text != "")
                    {
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                            FrmV.Show(this);
                        }
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                            FrmV.Show(this);
                        }
                    }
                }
                if (BtnSubmit.Text == "&Update")
                {
                    if (check() == true)
                    {
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                        {
                            if (GrdJobOrder.CurrentRow.Index > fillitem - 1)
                            {
                                Callsearch("Customer");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                FrmV.Show(this);
                            }
                        }
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                        {
                            if (GrdJobOrder.CurrentRow.Index > fillitem - 1)
                            {
                                Callsearch("Item");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else
                    {
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                            FrmV.Show(this);
                        }
                        if (GrdJobOrder.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void GrdJobOrder_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdJobOrder);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtPreparedBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("InspBy");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPreparedBy_Enter(object sender, EventArgs e)
        {
            //SW.VisibleF1Hlp(LblS4, LblHp, 0);
        }

        private void TxtPreparedBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("InspBy");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPreparedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("InspBy");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPreparedBy_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHp.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtJobOrdNo.Text != "")
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            LblHelpApp.Visible = true;
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtJobOrdNo.Text != "")
                    {
                        Callsearch("AppBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtJobOrdNo.Text != "")
                    {
                        Callsearch("AppBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtAppBy_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelpApp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSelectAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSelectAll.Checked == true)
            {
                for (int i = 0; i < GrdDepartment.Rows.Count - 1; i++)
                {
                    GrdDepartment.Rows[i].Cells[2].Value = true;
                }
            }
            else if (ChkSelectAll.Checked == false)
            {
                for (int i = 0; i < GrdDepartment.Rows.Count - 1; i++)
                {
                    GrdDepartment.Rows[i].Cells[2].Value = false;
                }
            }
        }

        private void TbJobOrder_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbJobOrder.SelectedTab.Text == "Edit")
                {
                    /* GrdJobOrder.Rows.Clear();
                     GrdDepartment.Rows.Clear();
                     SW.SWCntrlsClear(this);
                     StrAction = "Save";
                     FillGrid();
                     StrAction = "Cancel";
                     SW.SWFormButtonStatus(this, "Cancel");
                     TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013"; */

                     SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                     SW.SWCntrlsClear(this);
                     GrdDepartment.Rows.Clear();
                     GrdJobOrder.Rows.Clear();
                     FillDepartment();
                     FillGrid();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdJobOrder.Rows.Clear();
                        GrdDepartment.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                        ChkRev.Visible = false;
                        ChkClose.Visible = false;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CmbScheduleType.SelectedIndex = -1;
                        FillDepartment();
                        //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSJobOrdNo.Clear();
                TxtSItem.Clear();
                TxtSItemName.Clear();
                TxtFrom.Clear();
                TxtTo.Clear();
                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                FillGrid1();
                TxtSJobOrdNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmJobOrder_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Job Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Job Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmJobOrder_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Production Schedule");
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

        private void FrmJobOrder_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW1.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW1.CheckDateKeypress(TxtFrom, e);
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
              
              SW1.CheckDate(TxtFrom, TxtTo);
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


                            if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                                TxtFrom.Clear();
                            }

                            else
                            {

                                if (TxtSJobOrdNo.Text == "")
                                {
                                    DT = BL.SelectJobOrder("", "FromDt1", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                                }
                                else if (TxtSJobOrdNo.Text != "")
                                {
                                    DT = BL.SelectJobOrder(TxtSJobOrdNo.Text, "FromDt2", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                                }
                                //GrdSJobOrderEdit.Rows.Clear();
                                if (DT.Rows.Count > 0)
                                {
                                    GrdSJobOrderEdit.DataSource = DT;
                                    SW.SWRowHeaderNo(GrdSJobOrderEdit);
                                   /* for (int i = 0; i < DT.Rows.Count; i++)
                                    {
                                        GrdSJobOrderEdit.Rows.Add();
                                        GrdSJobOrderEdit.Rows[i].Cells[0].Value = DT.Rows[i]["JobOrderNo"].ToString();
                                        GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                                        GrdSJobOrderEdit.Rows[i].Cells[2].Value = DT.Rows[i]["LocationCode"].ToString();
                                        GrdSJobOrderEdit.Rows[i].Cells[3].Value = DT.Rows[i]["LocationName"].ToString();
                                        GrdSJobOrderEdit.Rows[i].Cells[4].Value = DT.Rows[i]["RevisionNo"].ToString();
                                    }*/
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
                SW1.CheckDate(TxtFrom, TxtTo);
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
                SW1.CheckDateKeypress(TxtTo, e);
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
                        if (TxtTo.Text.Length == 10)
                        {

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                            }

                           

                            else
                            {
                                if (TxtSJobOrdNo.Text == "")
                                {
                                    DT = BL.SelectJobOrder("", "FromDt1", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                                }
                                else if (TxtSJobOrdNo.Text != "")
                                {
                                    DT = BL.SelectJobOrder(TxtSJobOrdNo.Text, "FromDt2", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                                }
                                //GrdSJobOrderEdit.Rows.Clear();
                                if (DT.Rows.Count > 0)
                                {
                                    GrdSJobOrderEdit.DataSource = DT;
                                    SW.SWRowHeaderNo(GrdSJobOrderEdit);
                                   /* for (int i = 0; i < DT.Rows.Count; i++)
                                    {
                                        GrdSJobOrderEdit.Rows.Add();
                                        GrdSJobOrderEdit.Rows[i].Cells[0].Value = DT.Rows[i]["JobOrderNo"].ToString();
                                        GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                                        GrdSJobOrderEdit.Rows[i].Cells[2].Value = DT.Rows[i]["LocationCode"].ToString();
                                        GrdSJobOrderEdit.Rows[i].Cells[3].Value = DT.Rows[i]["LocationName"].ToString();
                                        GrdSJobOrderEdit.Rows[i].Cells[4].Value = DT.Rows[i]["RevisionNo"].ToString();
                                    }*/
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
                if (DTP5.Text != "")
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

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                //CodeGen();
                String Com = TxtLocationCode.Text + TxtJobOrdNo.Text + "/" + TxtAccYear.Text;
                LblRevNo.Visible = true;
                txtJobOrdRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                lblrevreason.Visible = true;
                txtrevreason.Visible = true;
                lblrevman.Visible = true;
                dtp2.Visible = true;
                txtRevDt.Visible = true;
                DataTable DtRevNo = new DataTable();
                DtRevNo = BL.SelectJobOrder(Com.ToString(), "RevNo", "", "", "");
                int count = 0;

                for(int i=0;i<DtRevNo.Rows.Count;i++)
                {
                    if (DtRevNo.Rows[i]["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DtRevNo.Rows[i]["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtJobOrdRev.Text = count.ToString();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                SW1.DatePickerValidation(dtp2);
            }

            else
            {
                LblRevNo.Visible = false;
                txtJobOrdRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                dtp2.Visible = true;
                txtRevDt.Visible = false;
                lblrevreason.Visible = false;
                txtrevreason.Visible = false;
                lblrevman.Visible = false;
            }
        }

        private void dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtRevDt.Text = Convert.ToDateTime(dtp2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRevDt_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(lblrevman, lbldate1, 0);
                //lbldate1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRevDt_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtRevDt_Leave(object sender, EventArgs e)
        {
            try
            {
                //lbldate1.Visible = false;
                if (txtRevDt.Text.Length < 10)
                {
                    SW.IsDate(txtRevDt.Text);
                    txtRevDt.Clear();
                }
                else
                {
                    if (SW1.ValidateLeafYear(txtRevDt) == false)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(txtRevDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("Revision Date Should be Within the Accounting Year", SW.strCompanyName);
                            txtRevDt.Clear();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbScheduleType.Text != string.Empty)
                    {
                        Callsearch("JCCalendar");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Schedule type should not be empty", SW.strCompanyName);
                    }
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label3, LblHp, 0);
        }

        private void TxtJCNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbScheduleType.Text != string.Empty)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("JCCalendar");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Schedule type should not be empty", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        if (CmbScheduleType.Text != string.Empty)
                        {
                            Callsearch("JCCalendar");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                        else
                        {
                            MessageBox.Show("Schedule type should not be empty",SW.strCompanyName);
                        }
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJCNo_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProdItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProdItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProdItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSItem.Text != "")
                {
                   // GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectJobOrder(TxtSJobOrdNo.Text, "TxtChanged", TxtSItem.Text, "", MdlAuto.StrAccYear);
                    if (dt.Rows.Count > 0)
                    {
                        GrdSJobOrderEdit.DataSource = dt;
                        SW.SWRowHeaderNo(GrdSJobOrderEdit);
                        /*for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSJobOrderEdit.Rows.Add();
                            GrdSJobOrderEdit.Rows[i].Cells[0].Value = dt.Rows[i]["JobOrderNo"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                            GrdSJobOrderEdit.Rows[i].Cells[2].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[3].Value = dt.Rows[i]["LocationName"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
                        }*/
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSItem.Clear();
            TxtSItemName.Clear();
            TxtSJobOrdNo.Clear();
           // GrdSJobOrderEdit.Rows.Clear();
            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            FillGrid();
        }



        private bool check()
        {

            bool Chk = false;
            DataTable CheckDtData = new DataTable();
            CheckDtData = BL.SelectJobOrder(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value), "CheckMove", "", "", "");
            if (CheckDtData.Rows.Count > 0)
            {
                for (int i = 0; i < CheckDtData.Rows.Count; i++)
                {
                    if (ChkReverseData("This Production Schedule No", "Tbl_JobCard", "JobOrderNo", CheckDtData.Rows[i]["GrdJobOrderNo"].ToString(), "", "", "Job Card") == false)
                   {
                       Chk = true;
                       return true;
                   }
           
                }

            }

            return Chk;
        }


    public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommon SW = new SWOTCommon();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = false;
             
            }
            else
            {
                _retChk = true;
            }
            vmCon.Close();
            return _retChk;
        }




      private void ChkRevQty()
        {
            Double RevQty, PndQty;
            string ItemCode = "";
            for (int i = 0; i < GrdJobOrder.RowCount - 1; i++)
            {
                if (ChkRev.Checked == true)
                {

                    ItemCode = Convert.ToString(GrdJobOrder.Rows[i].Cells[3].Value);
                    RevQty = Convert.ToDouble(GrdJobOrder.Rows[i].Cells[7].Value);
                    PndQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("Quantity", "ViwJobCardPnd", "SubAssJobCardNo", TxtLocationCode.Text + "" + TxtJobOrdNo.Text + "/" + TxtAccYear.Text, "ItemCode", ItemCode));

                    if (RevQty > 0)
                    {
                        if (RevQty < PndQty)
                        {
                            MessageBox.Show("Already JobCard  Completed :" + PndQty);
                            GrdJobOrder.Rows[i].Cells[7].Value = PndQty.ToString();
                            return;
                        }
                    }
                }


            }
        }

        private void GrdJobOrder_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
           
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdJobOrder.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdSchDt.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["JobOrderNo"].ToString() == TxtPartNo.Text) & (DtData2.Rows[inti]["ItemCode"].ToString() == txtPartname.Text))
                            {
                                GrdSchDt.Rows.Add();
                                GrdSchDt.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                GrdSchDt.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobOrder_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdJobOrder.CurrentCell.ColumnIndex == 7)
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if ((!string.IsNullOrEmpty(Convert.ToString(GrdJobOrder.CurrentRow.Cells[0].Value)) || !string.IsNullOrEmpty(Convert.ToString(GrdJobOrder.CurrentRow.Cells[1].Value))) && (GrdJobOrder.CurrentCell.ColumnIndex == 7))
                    {
                        if (Convert.ToDouble(GrdJobOrder.CurrentRow.Cells[7].Value) > 0)
                        {
                            groupBox1.Visible = false;
                            groupBox2.Visible = false;
                            groupBox3.Visible = false;
                            GrpInnSchedule.Visible = true;                            
                            GrpInnSchedule.BringToFront();
                            //GrpHd.SendToBack();
                            //GrbED.SendToBack();
                            //GrbSalesTax.SendToBack();
                            //GrbSubmit.SendToBack();
                            TxtPartNo.Text = TxtLocationCode.Text + TxtJobOrdNo.Text + '/' + TxtAccYear.Text;
                            string CustomerCode = Convert.ToString(GrdJobOrder.CurrentRow.Cells[1].Value);
                            txtPartname.Text = Convert.ToString(GrdJobOrder.CurrentRow.Cells[3].Value);
                            txtschqty.Text = Convert.ToString(GrdJobOrder.CurrentRow.Cells[7].Value);

                            DataTable dt = new DataTable();
                            dt = BL.JobOrderProcess(TxtLocationCode.Text, CustomerCode, txtPartname.Text, CmbMonth.Text, TxtYear.Text, "SelectInner");
                            int row = dt.Rows.Count;
                            GrdSchDt.Rows.Clear();
                            if (row > 0)
                            {
                                for (int i = 0; i < row; i++)
                                {
                                    GrdSchDt.Rows.Add();
                                    GrdSchDt.Rows[i].Cells[0].Value = Convert.ToDateTime(dt.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                                    GrdSchDt.Rows[i].Cells[1].Value = dt.Rows[i]["SchQty"].ToString();
                                    //row += 1;
                                }
                            }
                        }
                    }
                }
                else if (BtnSubmit.Text == "&Update")
                {
                    if ((!string.IsNullOrEmpty(Convert.ToString(GrdJobOrder.CurrentRow.Cells[0].Value)) || !string.IsNullOrEmpty(Convert.ToString(GrdJobOrder.CurrentRow.Cells[1].Value))) && (GrdJobOrder.CurrentCell.ColumnIndex == 7))
                    {
                        if (Convert.ToDouble(GrdJobOrder.CurrentRow.Cells[7].Value) > 0)
                        {
                            groupBox1.Visible = false;
                            groupBox2.Visible = false;
                            groupBox3.Visible = false;
                            GrpInnSchedule.Visible = true;
                            GrpInnSchedule.BringToFront();
                            //GrpHd.SendToBack();
                            //GrbED.SendToBack();
                            //GrbSalesTax.SendToBack();
                            //GrbSubmit.SendToBack();
                            TxtPartNo.Text = TxtLocationCode.Text + TxtJobOrdNo.Text + '/' + TxtAccYear.Text;
                            string CustomerCode = Convert.ToString(GrdJobOrder.CurrentRow.Cells[1].Value);
                            txtPartname.Text = Convert.ToString(GrdJobOrder.CurrentRow.Cells[3].Value);
                            txtschqty.Text = Convert.ToString(GrdJobOrder.CurrentRow.Cells[7].Value);

                            if (DtData2.Rows.Count >= 1)
                            {
                                FillInnerGrid(DtData2, "DtData2");
                            }
                        }
                    }
                }
            }
        }

        private void TxtJobOrdDate_LocationChanged(object sender, EventArgs e)
        {

        }

        private void DTP1_Validated(object sender, EventArgs e)
        {

        }

        private void CmbScheduleType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //TxtJCNo.Clear();
            //TxtJcFfrmDt.Clear();
            //TxtJCToDt.Clear();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (CmbMonth.SelectedIndex != -1 || CmbMonth.SelectedItem != null)
                    {
                        GrdJobOrder.Rows.Clear();
                        if (ChkTentative.Checked == false)
                        {
                            if (CmbCustGrp.Checked == true)
                            {
                                DataSet DS = new DataSet();
                                if (TxtCustomerName.Text == "" && TxtItemcode.Text == "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, "", "", CmbMonth.Text, TxtYear.Text, "GroupProcess");
                                }
                                else if (TxtCustomerName.Text != "" && TxtFGItemcode.Text != "" && TxtItemcode.Text == "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtFGItemcode.Text, CmbMonth.Text, TxtYear.Text, "GroupFGItemProcess");
                                }
                                else if (TxtCustomerName.Text != "" && TxtItemcode.Text == "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, "", CmbMonth.Text, TxtYear.Text, "GroupCustomerProcess");
                                }
                                else if (TxtCustomerName.Text != "" && TxtItemcode.Text != "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtItemcode.Text, CmbMonth.Text, TxtYear.Text, "GroupCustomerItemProcess");
                                }
                                else if (TxtCustomerName.Text == "" && TxtItemcode.Text != "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtItemcode.Text, CmbMonth.Text, TxtYear.Text, "GroupCustomerItem");
                                }
                                int row = DS.Tables[0].Rows.Count;
                                if (row > 0)
                                {
                                    for (int i = 0; i < row; i++)
                                    {
                                        GrdJobOrder.Rows.Add();
                                        GrdJobOrder.Rows[i].Cells[0].Value = TxtJobOrdNo.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccYear.Text;
                                        GrdJobOrder.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                                        GrdJobOrder.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                                        GrdJobOrder.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                                        GrdJobOrder.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                                        GrdJobOrder.Rows[i].Cells[5].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
                                        GrdJobOrder.Rows[i].Cells[6].Value = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
                                        GrdJobOrder.Rows[i].Cells[7].Value = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdJobOrder.Rows[i].Cells[5].Value));
                                        GrdJobOrder.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                        GrdJobOrder.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                                        GrdJobOrder.Rows[i].Cells[10].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["MinSchDate"]).ToString("dd/MM/yyyy");
                                        GrdJobOrder.Rows[i].Cells[11].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["MaxSchDate"]).ToString("dd/MM/yyyy");
                                    }
                                }


                            }
                            else
                            {

                                DataSet DS = new DataSet();
                                if (TxtCustomerName.Text == "" && TxtItemcode.Text == "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, "", "", CmbMonth.Text, TxtYear.Text, "Process");
                                }
                                else if (TxtCustomerName.Text != "" && TxtFGItemcode.Text != "" && TxtItemcode.Text == "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtFGItemcode.Text, CmbMonth.Text, TxtYear.Text, "FGItemProcess");
                                }
                                else if (TxtCustomerName.Text != "" && TxtItemcode.Text == "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, "", CmbMonth.Text, TxtYear.Text, "CustomerProcess");
                                }
                                else if (TxtCustomerName.Text != "" && TxtItemcode.Text != "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtItemcode.Text, CmbMonth.Text, TxtYear.Text, "CustomerItemProcess");
                                }
                                else if (TxtCustomerName.Text == "" && TxtItemcode.Text != "")
                                {
                                    DS = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtItemcode.Text, CmbMonth.Text, TxtYear.Text, "CustomerItem");
                                }
                                int row = DS.Tables[0].Rows.Count;
                                if (row > 0)
                                {
                                    for (int i = 0; i < row; i++)
                                    {
                                        GrdJobOrder.Rows.Add();
                                        GrdJobOrder.Rows[i].Cells[0].Value = TxtJobOrdNo.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccYear.Text;
                                        GrdJobOrder.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                                        GrdJobOrder.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                                        GrdJobOrder.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                                        GrdJobOrder.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                                        GrdJobOrder.Rows[i].Cells[5].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
                                        GrdJobOrder.Rows[i].Cells[6].Value = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartCode"].ToString());
                                        GrdJobOrder.Rows[i].Cells[7].Value = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdJobOrder.Rows[i].Cells[5].Value));
                                        GrdJobOrder.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                                        GrdJobOrder.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["UOM"].ToString();
                                        GrdJobOrder.Rows[i].Cells[10].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["MinSchDate"]).ToString("dd/MM/yyyy");
                                        GrdJobOrder.Rows[i].Cells[11].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["MaxSchDate"]).ToString("dd/MM/yyyy");
                                    }
                                }
                            }
                        }
                        else if (ChkTentative.Checked == true)
                        {
                            DataSet DS1 = new DataSet();
                            if (TxtCustomerName.Text == "" && TxtItemcode.Text == "")
                            {
                                DS1 = BL.ProcessJobOrder(TxtLocationCode.Text, "", "", CmbMonth.Text, TxtYear.Text, "TenProcess");
                            }
                            else if (TxtCustomerName.Text != "" && TxtItemcode.Text == "")
                            {
                                DS1 = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, "", CmbMonth.Text, TxtYear.Text, "CustomerTenProcess");
                            }
                            else if (TxtCustomerName.Text != "" && TxtItemcode.Text != "")
                            {
                                DS1 = BL.ProcessJobOrder(TxtLocationCode.Text, TxtCustomerName.Text, TxtItemcode.Text, CmbMonth.Text, TxtYear.Text, "CustomerItemTenProcess");
                            }
                            int row = DS1.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                for (int i = 0; i < row; i++)
                                {
                                    GrdJobOrder.Rows.Add();
                                    GrdJobOrder.Rows[i].Cells[0].Value = TxtJobOrdNo.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccYear.Text;
                                    GrdJobOrder.Rows[i].Cells[1].Value = DS1.Tables[0].Rows[i]["CustomerCode"].ToString();
                                    GrdJobOrder.Rows[i].Cells[2].Value = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS1.Tables[0].Rows[i]["CustomerCode"].ToString());
                                    GrdJobOrder.Rows[i].Cells[3].Value = DS1.Tables[0].Rows[i]["PartNo"].ToString();
                                    GrdJobOrder.Rows[i].Cells[4].Value = DS1.Tables[0].Rows[i]["PartName"].ToString();
                                    GrdJobOrder.Rows[i].Cells[5].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS1.Tables[0].Rows[i]["PartNo"].ToString());
                                    GrdJobOrder.Rows[i].Cells[6].Value = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", DS1.Tables[0].Rows[i]["PartNo"].ToString());
                                    GrdJobOrder.Rows[i].Cells[7].Value = SW.SWGet_Name("SubGroupName", "Tbl_ItemSubGroup", "SubGroupCode", Convert.ToString(GrdJobOrder.Rows[i].Cells[5].Value));
                                    GrdJobOrder.Rows[i].Cells[8].Value = DS1.Tables[0].Rows[i]["Qty"].ToString();
                                    GrdJobOrder.Rows[i].Cells[9].Value = DS1.Tables[0].Rows[i]["UOM"].ToString();
                                    GrdJobOrder.Rows[i].Cells[10].Value = Convert.ToDateTime(DS1.Tables[0].Rows[i]["MinSchDate"]).ToString("dd/MM/yyyy");
                                    GrdJobOrder.Rows[i].Cells[11].Value = Convert.ToDateTime(DS1.Tables[0].Rows[i]["MaxSchDate"]).ToString("dd/MM/yyyy");
                                }
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Month Should not be empty", SW.strCompanyName);
                        CmbMonth.Focus();
                        return;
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

        private void GrdSchDt_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchDt);
        }

        private void GrdSchDt_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchDt);
        }

        private void InnerTotal()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                Txttotal.Text = _TotAmt.ToString();
            }
        }

        private void GrdSchDt_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                InnerTotal();
                //if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                //{
                //    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtJobOrdDate.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "Production Schedule Date") == false)
                //    {
                //        GrdSchDt.CurrentRow.Cells[0].Value = "";
                //        GrdSchDt.Focus();
                //    }
                //}
            }
            if (GrdSchDt.RowCount > 1)
            {
                LblInnDelRow.Visible = true;
            }
            else
            {
                LblInnDelRow.Visible = false;
            }
            if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
            {
                GrdSchDt.CurrentRow.Cells[0].ReadOnly = false;
                GrdSchDt.CurrentRow.Cells[1].ReadOnly = false;
            }
            else
            {
                GrdSchDt.CurrentRow.Cells[1].ReadOnly = true;
            }
        }

        private void GrdSchDt_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSchDt.CurrentCell.ColumnIndex == 0 || GrdSchDt.CurrentCell.ColumnIndex == 1)
            {
                InnerTotal();
                //if (Convert.ToString(GrdSchDt.CurrentRow.Cells[0].Value) != "")
                //{
                //    if (SW.EntryDtChkLess("Schedule Date", Convert.ToDateTime(TxtJobOrdDate.Text), Convert.ToDateTime(GrdSchDt.CurrentRow.Cells[0].Value), "Production Schedule Date") == false)
                //    {
                //        GrdSchDt.CurrentRow.Cells[0].Value = "";
                //        GrdSchDt.Focus();
                //    }
                //}
                if (GrdSchDt.RowCount > 1)
                {
                    LblInnDelRow.Visible = true;
                }
                else
                {
                    LblInnDelRow.Visible = false;
                }
            }
        }

        private void InnerDataDelF2(DataTable DT2, String JobOrderNo, String ItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtJobOrdNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntSchNo & (DtData2.Rows[j - 1][3].ToString() == ItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void GrdSchDt_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F2;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdSchDt.Rows.Count > 0)
                    {
                        SW.STRowDelete(GrdSchDt);
                        InnerDataDelF2(DtData2, TxtPartNo.Text, txtPartname.Text);
                    }
                }
                SW.SWRowHeaderNo(GrdSchDt);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TotalSchQty()
        {
            Double _Amount, _GridAmount, _TotAmt;
            _TotAmt = 0;
            for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
            {
                _Amount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                GrdSchDt.Rows[i].Cells[1].Value = Convert.ToDouble(_Amount);
                _GridAmount = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                _TotAmt = _TotAmt + _GridAmount;
                Txttotal.Text = _TotAmt.ToString();
            }          
        }

        private void InnerDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtJobOrdNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartNo = Convert.ToString(GrdJobOrder.CurrentRow.Cells[3].Value);
                        if ((DtData2.Rows[j - 1][0].ToString() == VntSchNo & DtData2.Rows[j - 1][3].ToString() == PartNo))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData2);
                for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["JobOrderNo"] = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtJobOrdNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                    DRow2["GrdJobOrderNo"] = Convert.ToString(TxtLocationCode.Text + GrdJobOrder.CurrentRow.Cells[0].Value);
                    DRow2["CustomerCode"] = Convert.ToString(GrdJobOrder.CurrentRow.Cells[1].Value);
                    DRow2["ItemCode"] = Convert.ToString(GrdJobOrder.CurrentRow.Cells[3].Value);
                    DRow2["ScheduleDate"] = Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value);
                    DRow2["Quantity"] = Convert.ToString(GrdSchDt.Rows[i].Cells[1].Value);
                    DRow2["SINO"] = Convert.ToInt16(i + 1);
                    DRow2["RowNo"] = Convert.ToInt16(GrdJobOrder.CurrentCell.RowIndex + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Visibletrue()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = true;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = true;
            }
            LblHelp1.Visible = false;
            LblDelRow.Visible = false;
        }

        private void btnOk_Click(object sender, EventArgs e)
        {
            try
            {
                TotalSchQty();
                double qty = Convert.ToDouble(GrdJobOrder.CurrentRow.Cells[7].Value);
                double count = 0.0;
                double a = 0.0;
                for (int i = 0; i < GrdSchDt.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSchDt.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Schedule Date should not be empty", SW.strCompanyName);
                        GrdSchDt.Rows[i].Cells[1].Value = 0.00;
                        GrdSchDt.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdSchDt.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                }
                for (int i = 0; i < GrdSchDt.RowCount - 1; i++)
                {
                    String Month1;
                    Month1 = CmbMonth.Text;
                    String Month2;
                    Month2 = Convert.ToDateTime(GrdSchDt.Rows[i].Cells[0].Value).ToString("MMM");
                    if (Month2 != Month1)
                    {
                        MessageBox.Show("Schedule Month:" + Month1, SW.strCompanyName);
                        return;
                    }
                }
                if (qty == a)
                {
                    DataTable_Read();
                    Visibletrue();
                    GrpInnSchedule.Visible = false;
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    //GrdJobOrder.Visible = true;
                    //GrdSchDt.Visible = false;
                    LblHelp1.Visible = false;
                    //LblHelp.Visible = false;
                    //LblDate.Visible = false;
                    //groupBox1.Visible = true;
                    //groupBox2.Visible = true;
                    LblRemarks.Visible = true;
                    //txtRemarks.Visible = true;
                    BtnSubmit.Visible = true;
                    BtnCancel.Visible = true;
                    GrdJobOrder.Focus();
                }
                else
                {
                    MessageBox.Show("Total Quantity mismatch with Schedule Quantity::" + qty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnCancle_Click(object sender, EventArgs e)
        {
            try
            {
                GrpInnSchedule.Visible = false;
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                //GrdJobOrder.Visible = true;                
                //GrdSchDt.Visible = false;
                Visibletrue();
                LblHelp1.Visible = false;
                //LblHelp.Visible = false;
                //LblDate.Visible = false;
                //groupBox1.Visible = true;
                //groupBox2.Visible = true;
                LblRemarks.Visible = true;
                //txtRemarks.Visible = true;
                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;
                GrdSchDt.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSJobOrderEdit_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSJobOrderEdit);
        }

        private void GrdSJobOrderEdit_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdSJobOrderEdit);
        }

        private void TxtCustomerName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("CustomerName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CustomerName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtCustomerName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("CustomerName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdJobOrder.Rows.Count - 1; i++)
                {
                    GrdJobOrder.Rows[i].Cells[13].Value = true;
                }
            }
            else
            {
                for (int i = 0; i < GrdJobOrder.Rows.Count - 1; i++)
                {
                    GrdJobOrder.Rows[i].Cells[13].Value = false;
                }
            }
        }

        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Itemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Itemcode");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                // ── ADD THIS BLOCK ──────────────────────────────
                if (e.KeyCode == Keys.Escape)
                {
                    TxtItemcode.Clear();

                    ResetGridHighlight();
                }
                // ───────────────────────────────────────────────
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtItemcode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                SearchAndHighlightItemCode();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void SearchAndHighlightItemCode()
        {
            try
            {
                string searchText = TxtItemcode.Text.Trim().ToUpper();

                if (string.IsNullOrEmpty(searchText))
                {
                    ResetGridHighlight();
                    return;
                }

                int matchedRow = -1;

                foreach (DataGridViewRow row in GrdJobOrder.Rows)
                {
                    if (row.IsNewRow) continue;

                    string itemCode = Convert.ToString(row.Cells["Column2"].Value).Trim().ToUpper();

                    if (itemCode == searchText)
                    {
                        // Exact match - Green
                        row.DefaultCellStyle.BackColor = Color.LightGreen;
                        row.Visible = true;
                        if (matchedRow == -1)
                            matchedRow = row.Index;
                    }
                    else if (itemCode.Contains(searchText))
                    {
                        // Partial match - Yellow
                        row.DefaultCellStyle.BackColor = Color.Yellow;
                        row.Visible = true;
                        if (matchedRow == -1)
                            matchedRow = row.Index;
                    }
                    else
                    {
                        // No match - reset
                        row.DefaultCellStyle.BackColor = Color.White;
                        row.Visible = true;
                    }
                }

                // Bring first matched row to top
                if (matchedRow != -1)
                {
                    GrdJobOrder.FirstDisplayedScrollingRowIndex = matchedRow;
                    GrdJobOrder.CurrentCell = GrdJobOrder.Rows[matchedRow].Cells[0];
                }
                else
                {
                    MessageBox.Show("Item Code not found!", "Search",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SearchAndHighlightItemCode1()
        {
            try
            {
                string searchText = TxtFGItemcode.Text.Trim().ToUpper();

                if (string.IsNullOrEmpty(searchText))
                {
                    ResetGridHighlight();
                    return;
                }

                int matchedRow = -1;

                foreach (DataGridViewRow row in GrdJobOrder.Rows)
                {
                    if (row.IsNewRow) continue;

                    string itemCode = Convert.ToString(row.Cells["Column2"].Value).Trim().ToUpper();

                    if (itemCode == searchText)
                    {
                        // Exact match - Green
                        row.DefaultCellStyle.BackColor = Color.LightGreen;
                        row.Visible = true;
                        if (matchedRow == -1)
                            matchedRow = row.Index;
                    }
                    else if (itemCode.Contains(searchText))
                    {
                        // Partial match - Yellow
                        row.DefaultCellStyle.BackColor = Color.Yellow;
                        row.Visible = true;
                        if (matchedRow == -1)
                            matchedRow = row.Index;
                    }
                    else
                    {
                        // No match - reset
                        row.DefaultCellStyle.BackColor = Color.White;
                        row.Visible = true;
                    }
                }

                // Bring first matched row to top
                if (matchedRow != -1)
                {
                    GrdJobOrder.FirstDisplayedScrollingRowIndex = matchedRow;
                    GrdJobOrder.CurrentCell = GrdJobOrder.Rows[matchedRow].Cells[0];
                }
                else
                {
                    MessageBox.Show("Item Code not found!", "Search",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ResetGridHighlight()
        {
            try
            {
                foreach (DataGridViewRow row in GrdJobOrder.Rows)
                {
                    if (row.IsNewRow) continue;
                    row.DefaultCellStyle.BackColor = Color.White;
                    row.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFGItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("FGItemcode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFGItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FGItemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                // ── ADD THIS BLOCK ──────────────────────────────
                if (e.KeyCode == Keys.Escape)
                {
                    TxtFGItemcode.Clear();

                    ResetGridHighlight();
                }
                // ───────────────────────────────────────────────
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFGItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("FGItemcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "JobOrder");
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

        private void TxtFGItemcode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                SearchAndHighlightItemCode();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbCustGrp_CheckedChanged(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {

                TxtCustomerName.Clear();
                TxtCustomerCode.Clear();
                GrdJobOrder.Rows.Clear();
            }
        }
    }
}
