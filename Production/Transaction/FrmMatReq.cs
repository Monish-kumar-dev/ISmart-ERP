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
    public partial class FrmMatReq : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();      
        String StrAction,ErrorResult;
        int _intInc_No;
        String RMPart = ""; Double InnerReqnoQty = 0;
        DataTable DT = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable  DtData2 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1;
        SqlConnection con;
        SqlDataAdapter SDA;
        Double RequiredQty = 0.00;
        Double OldQty = 0.00;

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

        public FrmMatReq()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtReqBy.Text = MdlAuto.StrUserName;
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        txtAccyr.Text = MdlAuto.StrAccYearNew;
                        _intInc_No = SW.SWGetMaxCode("Tbl_MatReqHd", "Inc_No", "LocationCode", "AccYear",txtAccyr.Text, TxtLocationCode.Text);
                        txtReqNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));
                        txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                        txtAccyr.Text = MdlAuto.StrAccYearNew;
                        _intInc_No = SW.SWGetMaxCode("Tbl_MatReqHd", "Inc_No", "LocationCode", "AccYear", txtAccyr.Text, TxtLocationCode.Text);
                        txtReqNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));
                         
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


        public void Callsearch(string _strOpt)
        {
            try
            {
               switch (_strOpt)
                {
                    case "MatReq":
                        //if (String.IsNullOrEmpty(TxtSItemCode.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct C.ReqNo,C.ReqDt,C.JobInitiationNo,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatReq", "C.ReqNo", "C.ReqDt", this, "where", "Request No", "Request Date", "Desc", "C.JobInitiationNo", "JobInitiation No", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name",  "", 0, "");
                        //}
                        //else if (!String.IsNullOrEmpty(TxtSItemCode.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct C.ReqNo,C.ReqDt,C.JobInitiationNo,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and A.ItemCode = '" + TxtSItemCode.Text + "' and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatReq", "C.ReqNo", "C.ReqDt", this, "where", "Request No", "Request Date", "Desc", "C.JobInitiationNo", "JobInitiation No", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", 0, "");
                        //}
                        //else if (String.IsNullOrEmpty(TxtSItemCode.Text) && !String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct C.ReqNo,C.ReqDt,C.JobInitiationNo,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and C.JobInitiationNo = '" + TxtSJobInitiation.Text + "' and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "MatReq", "C.ReqNo", "C.ReqDt", this, "where", "Request No", "Request Date", "Desc", "C.JobInitiationNo", "JobInitiation No", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", 0, "");
                        //}
                        String Str = "SELECT Distinct C.ReqNo,C.ReqDt,C.JobInitiationNo,A.JobCardNo,a.JobCardDate,A.ItemCode,B.ItemName FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtSItemCode.Text != "")
                        {
                            Str = Str + " " + "and" + " " + "A.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                        else if (TxtSJobInitiation.Text != "")
                        {
                            Str = Str + " " + "and" + " " + "C.JobInitiationNo=" + "'" + TxtSJobInitiation.Text + "'";
                        }
                        else if(TxtSLocCode.Text !="")
                        {
                            Str = Str + " " + "and" + " " + "C.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                       SW.SWComSearch(Str, "MatReq", "C.ReqNo", "C.ReqDt", this, "where", "Request No", "Request Date", "Desc", "C.JobInitiationNo", "JobInitiation No", "A.JobCardNo", "JobCard No", "a.JobCardDate", "JobCard Date", "A.ItemCode", "Item Code", "B.ItemName", "Item Name", "", 0, "");
                       break;

                    case "Employee":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Employ":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employ", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Job":
                        SW.SWComSearch("SELECT DISTINCT JobCardNo,JobCardDate,ItemCode,ItemName,Qty,Uom FROM ViwMatReqPnd where LocationCode = '" + TxtLocationCode.Text + "'", "Job", "JobCardNo", "JobCardDate", this, "where", "JobCard No", "JobCard Date", "Desc", "ItemCode", "Item Code", "ItemName", "Item Name", "Qty", "Quantity", "Uom", "Uom", "", "", "", 0, "");
                       break;

                    case "SFMat":
                      
                        String Item = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", TxtItemCode.Text);
                        String OpNo = SW.SWGet_Name("OpNo", "Tbl_FlowProcessDt", "RetItemCode", TxtItemCode.Text);
                        if (OpNo == "" || OpNo == null)
                        {
                            OpNo = "0";
                        }
                        String Sql = "  select Distinct  a.MainGroup,C.MainGroupName,b.ItemCode,D.ItemName,a.UOM from ViwItem a,Tbl_JobInitiationDt b,Tbl_MainGroup C,Tbl_ItemHd D where a.ItemCode=B.ItemCode and a.MainGroup=C.MainGroupCode and A.ItemCode=D.ItemCode and b.FGCode='" + Item + "'  union  select Distinct  a.MainGroup,C.MainGroupName,b.EqualItemCode,D.ItemName,a.UOM from ViwItem a,Tbl_JobInitiationDt b,Tbl_MainGroup C,Tbl_ItemHd D where a.ItemCode=B.EqualItemCode and a.MainGroup=C.MainGroupCode and A.ItemCode=D.ItemCode and b.FGCode='" + Item + "' ";
                       //String Sql = "select a.MainGroup,C.MainGroupName,a.ItemCode,D.ItemName,a.UOM from ViwItem a,Tbl_FlowProcessDt b,Tbl_MainGroup C,Tbl_ItemHd D where a.ItemCode=B.RetItemCode and a.MainGroup=C.MainGroupCode and A.ItemCode=D.ItemCode and b.ItemCode='" + Item + "' and a.ItemCode!='" + TxtItemCode.Text + "' and b.OpNo<'" + OpNo + "'";
                       ////(kaandra)String Sql = "select distinct a.MainGroup,C.MainGroupName, b.MaterialCode,b.MaterialName,a.UOM from ViwItem a,Tbl_BOMDt b,Tbl_MainGroup C where a.ItemCode=B.PartCode and a.MainGroup=C.MainGroupCode   and b.PartCode='" + Item + "'";
                       SW.SWComSearch(Sql, "SFMat", "a.MainGroup", "C.MainGroupName", this, "where", "Group Code", "Group Name", "Desc", "a.ItemCode", "Item Code", "D.ItemName", "Item Name", "a.UOM", "UOM", "", "", "", "", "", 0, "");
                        //(kaandra)SW.SWComSearch(Sql, "SFMat", "a.MainGroup", "C.MainGroupName", this, "where", "Group Code", "Group Name", "Desc", "b.MaterialCode", "Item Code", "b.MaterialName", "Item Name", "a.UOM", "UOM", "", "", "", "", "", 0, "");
                        break;

                    case "Material":
                        string ItemCode = SW.SWGetTblFld("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value), "", "", "", "");
                       // SW.SWComSearch("select distinct b.GroupCode,b.MatCode,b.MatName,b.UOM,b.Flag from ViwMatReqPnd a,ViwBom b where substring(a.ItemCode,0,len(a.ItemCode)-Charindex('-',reverse(a.ItemCode),0)+1)='" + ItemCode + "' and a.JobCardNo='" + Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value) + "' and substring(a.ItemCode,0,len(a.ItemCode)-Charindex('-',reverse(a.ItemCode),0)+1)=b.ItemCode", "Material", "b.GroupCode", "b.MatCode", this, "where", "Group Code", "Material Code", "Desc", "b.MatName", "Material Name", "b.UOM", "UOM", "b.Flag", "Material Type", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                   case "JobcardNo":
                        SW.SWComSearch("select distinct a.JobCardNo,a.JobCardDate,a.ItemCode,a.JobCardQty,a.UOM from ViwJobIniReqPndNew a where a.LocationCode = '" + TxtLocationCode.Text + "'", "JobcardNo", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "a.ItemCode", "Item Code", "a.JobCardQty", "JobCard Qty", "a.UOM", "UOM", "", "", "", "", "", 0, "");
                        break;
                    case "JobInitiation":
                        //////SW.SWComSearch("select distinct a.JobInitiationNo,a.JobInitiationDate,a.JobCardNo,a.ItemCode,C.ItemName,c.CustomerPartNo from Tbl_JobInitiationHd  a,ViwJobIniReqPnd b,Tbl_ItemHd c where a.JobInitiationNo=b.JobInitiationNo and a.ItemCode=c.Itemcode and  a.LocationCode = '" + TxtLocationCode.Text + "'", "JobInitiation", "a.JobInitiationNo", "a.JobInitiationDate", this, "where", "Job Initiation No", "Job Initiation Date", "Asc", "a.JobCardNo", "JobCard No", "a.ItemCode", "Item Code", "c.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        ////SW.SWComSearch("select distinct a.JobInitiationNo,a.JobInitiationDate,b.JobCardNo,b.ItemCode,C.ItemName,c.CustomerPartNo from Tbl_JobInitiationHd  a,ViwJobIniReqPnd b,Tbl_ItemHd c where a.JobInitiationNo=b.JobInitiationNo and b.ItemCode=c.Itemcode  and  a.LocationCode = '" + TxtLocationCode.Text + "'", "JobInitiation", "a.JobInitiationNo", "a.JobInitiationDate", this, "where", "Job Initiation No", "Job Initiation Date", "Asc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Item Code", "c.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct a.JobInitiationNo,a.JobInitiationDate,b.JobCardNo,b.ItemCode,C.ItemName,c.CustomerPartNo from Tbl_JobInitiationHd  a,ViwJobIniReqPnd b,Tbl_ItemHd c where a.JobInitiationNo=b.JobInitiationNo and b.ItemCode=c.Itemcode  and  a.LocationCode = '" + TxtLocationCode.Text + "'", "JobInitiation", "a.JobInitiationNo", "a.JobInitiationDate", this, "where", "Job Initiation No", "Job Initiation Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Item Code", "c.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.JobInitiationNo,a.JobInitiationDate,b.JobCardNo,b.ItemCode,C.ItemName,c.CustomerPartNo from Tbl_JobInitiationHd  a,ViwJobIniReqPnd b,Tbl_ItemHd c where a.JobInitiationNo=b.JobInitiationNo and b.ItemCode=c.Itemcode  and  b.LocationCode = '" + TxtLocationCode.Text + "'", "JobInitiation", "a.JobInitiationNo", "a.JobInitiationDate", this, "where", "Job Initiation No", "Job Initiation Date", "Desc", "b.JobCardNo", "JobCard No", "b.ItemCode", "Item Code", "c.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");

                        break;

                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_MatReqHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SJobInitiation":
                        //if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSReq.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and  a.LocationCode = '" + TxtSLocCode.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else if (String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSReq.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and A.ReqNo = '" + TxtSReq.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else if (String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSReq.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and B.ItemCode = '" + TxtSItemCode.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSReq.Text) && String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and  a.LocationCode = '" + TxtSLocCode.Text + "' and A.ReqNo = '" + TxtSReq.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && String.IsNullOrEmpty(TxtSReq.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and  a.LocationCode = '" + TxtSLocCode.Text + "' and B.ItemCode = '" + TxtSItemCode.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else if (String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSReq.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and A.ReqNo = '" + TxtSReq.Text + "' and B.ItemCode = '" + TxtSItemCode.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else if (!String.IsNullOrEmpty(TxtSLocCode.Text) && !String.IsNullOrEmpty(TxtSReq.Text) && !String.IsNullOrEmpty(TxtSItemCode.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and  a.LocationCode = '" + TxtSLocCode.Text + "' and A.ReqNo = '" + TxtSReq.Text + "' and B.ItemCode = '" + TxtSItemCode.Text + "' and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        //else
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "Job Initiation No", "JobCard No", "Asc", "b.JobCardDate", "Jobcard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                        //}
                        String Str1 = "SELECT Distinct A.JobInitiationNo,B.JobCardNo,b.JobCardDate,B.ItemCode,C.ItemName FROM Tbl_MatReqHd A,Tbl_JobInitiationHd B,Tbl_ItemHd C where A.JobInitiationNo = B.JobInitiationNo and B.ItemCode = C.ItemCode and A.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtSItemCode.Text != "")
                        {
                            Str1 = Str1 + " " + "and" + " " + "B.ItemCode=" + "'" + TxtSItemCode.Text + "'";
                        }
                        else if (TxtSReq.Text != "")
                        {
                            Str1 = Str1 + " " + "and" + " " + "A.ReqNo=" + "'" + TxtSReq.Text + "'";
                        }
                        else if(TxtSLocCode.Text !="")
                        {
                            Str1 = Str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        SW.SWComSearch(Str1, "SJobInitiation", "A.JobInitiationNo", "B.JobCardNo", this, "where", "JobInitiation No", "JobCard No", "Desc", "B.JobCardDate", "JobCard Date", "B.ItemCode", "Item Code", "C.ItemName", "Item Name", "", "", "", "", "", 0, "");
                       break;


                   case "SItem":
                        //if (!String.IsNullOrEmpty(TxtSReq.Text) && String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and A.ReqNo = '" + TxtSReq.Text + "' and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (String.IsNullOrEmpty(TxtSReq.Text) && !String.IsNullOrEmpty(TxtSJobInitiation.Text))
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and C.JobInitiationNo = '" + TxtSJobInitiation.Text + "' and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else
                        //{
                        //    SW.SWComSearch("SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                       String Str2 = "SELECT Distinct A.ItemCode,B.ItemName,b.CustomerPartNo FROM Tbl_MatReqDt A,Tbl_ItemHd B,Tbl_MatReqHd C where A.ItemCode = B.ItemCode and A.ReqNo = C.ReqNo and C.ReqDt Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                       if (TxtSJobInitiation.Text != "")
                        {
                            Str2 = Str2 + " " + "and" + " " + "C.JobInitiationNo=" + "'" + TxtSJobInitiation.Text + "'";
                        }
                        else if (TxtSReq.Text != "")
                        {
                            Str2 = Str2 + " " + "and" + " " + "A.ReqNo=" + "'" + TxtSReq.Text + "'";
                        }
                        else if(TxtSLocCode.Text !="")
                        {
                            Str2 = Str2 + " " + "and" + " " + "C.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                       SW.SWComSearch(Str2, "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                       break;

                   case "BItem":
                        SW.SWComSearch("select distinct MaterialCode,MaterialName,UOM from Tbl_BOMDt", "BItem", "MaterialCode", "MaterialName", this, "", "Item Code", "Item Name", "Desc", "UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                   case "Item":
                        if (CmbReqType.Text == "WIP Request")
                        {
                            string Blank1 = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                            SW.SWComSearch(" select  GroupCode,  GroupName,Retitemcode,RetItemName, Uom  from Viwflowprocessdt where ItemCode='" + Blank1 + "'", "SFMat", "GroupCode", "GroupName", this, "where", "Group Code", "Group Name", "Desc", "Retitemcode", "Item Code", "RetItemName", "Item Name", "UOM", "UOM", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            string Blank = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                            SW.SWComSearch("select distinct b.MainGroup,c.MainGroupName,a.PartCode,b.ItemName,b.UOM from Tbl_BOMHd a,Tbl_ItemHd b,Tbl_MainGroup c where a.PartCode=b.ItemCode and b.MainGroup=c.MainGroupCode", "Item", "b.MainGroup", "c.MainGroupName", this, "where", "Group Code", "Group Name", "Desc", "a.PartCode", "Item Code", "b.ItemName", "Item Name", "b.UOM", "UOM", "", "", "", "", "", 0, "");
                        }
                        break;

                   case "JobCardProcess":
                        SW.SWComSearch("select a.JobCardNo,a.JobCardDate from Tbl_PrdProcessCostHd a where  a.JobCardNo not in (select JobInitiationNo from Tbl_MatReqHd) and a.LocationCode = '" + TxtLocationCode.Text + "'", "JobCardProcess", "a.JobCardNo", "a.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "MatReq":
                        TxtSReq.Text = FrmView.listvar;
                        break;

                    case "Employee":
                        txtReqBy.Text = FrmView.ListSubVar;
                        txtAppvBy.Focus();
                        break;

                    case "JobInitiation":
                        //TxtJobInitNo.Text = FrmView.listvar.Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        TxtJobInitNo.Text = FrmView.listvar;
                        TxtJobIniDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        JobInitFillGrid(FrmView.listvar,FrmView.ListSubVar2);
                        GridMatReq.Focus();
                        break;


                    case "JobCardProcess":
                        TxtJobInitNo.Text = FrmView.listvar;
                        TxtJobIniDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        JobInitFillGrid1(FrmView.listvar);
                        GridMatReq1.Focus();
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SJobInitiation":
                        TxtSJobInitiation.Text = FrmView.listvar;
                        break;

                    case "SItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Employ":
                        txtAppvBy.Text = FrmView.ListSubVar;
                        GridMatReq.Focus();
                        break;
                    case "JobcardNo":
                        string LocType = "";
                        int RowCount1 = GridMatReq.RowCount;
                        if ((GridMatReq.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridMatReq, FrmView.listvar, FrmView.ListSubVar, 0, 3))
                            {
                                RowCount1 = GridMatReq.RowCount;
                                GridMatReq.Rows.Add();
                                GridMatReq.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                                GridMatReq.Rows[RowCount1 - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                //GridMatReq.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("TypeName", "ViwMaterial", "PartNo", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount1 - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GridMatReq.Rows[RowCount1 - 1].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount1 - 1].Cells[5].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount1 - 1].Cells[6].Value = FrmView.ListSubVar2;
                                GridMatReq.Rows[RowCount1 - 1].Cells[7].Value = FrmView.ListSubVar3;
                                //GridMatReq.Rows[RowCount1 - 1].Cells[7].Selected = true;
                                //////GridMatReq.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_NameTwo("TypeName", "Tbl_FlowProcessDt", "PartNo", FrmView.ListSubVar1, "OpNo", "10");
                                //GridMatReq.CurrentCell = GridMatReq.Rows[RowCount1 - 1].Cells[7];
                               
                                if (txtRemarks.Text == "")
                                {
                                    txtRemarks.Text = SW.SWGet_Name("Remarks", "Tbl_JobCard", "JobCardNo", FrmView.listvar.ToString());
                                }
                                //  GridMatReq.Rows[i].Cells[10].Value = SW.SWGet_Name("Remarks","Tbl_JobCard","JobCardNo",DTSubAssembly.Rows[i]["JobCardNo"].ToString());
                                ///  LocType = SW.SWGet_Name("LocationType", "ViwJobCard", "SubAssJobCardNo", DTSubAssembly.Rows[i]["JobCardNo"].ToString());

                                LocType = SW.SWGet_NameTwo("LocationCode", "T002_ToolFlowProcessInner", "ItemCode", FrmView.ListSubVar1.ToString(), "FirstOpeartion", "1");


                                if (LocType.ToUpper() == "INHOUSE")
                                {
                                    GridMatReq.Rows[RowCount1 - 1].Cells[9].Value = "InHouse";
                                }
                                else if (LocType.ToUpper() == "SUBCONTRACTOR")
                                {
                                    GridMatReq.Rows[RowCount1 - 1].Cells[9].Value = "SubContractor";
                                }
                                else
                                {
                                    GridMatReq.Rows[RowCount1 - 1].Cells[9].Value = "Both";
                                }
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridMatReq, FrmView.listvar, FrmView.ListSubVar, 0, 3))
                            {
                             
                                GridMatReq.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridMatReq.CurrentRow.Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                //GridMatReq.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("TypeName", "ViwMaterial", "PartNo", FrmView.ListSubVar1);
                                GridMatReq.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                GridMatReq.CurrentRow.Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GridMatReq.CurrentRow.Cells[5].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GridMatReq.CurrentRow.Cells[6].Value = FrmView.ListSubVar2;
                                GridMatReq.CurrentRow.Cells[7].Value = FrmView.ListSubVar3;
                                //GridMatReq.Rows[RowCount - 1].Cells[8].Value = SW.SWGet_NameTwo("TypeName", "Tbl_FlowProcessDt", "PartNo", FrmView.ListSubVar1, "OpNo", "10");
                                //GridMatReq.CurrentRow.Cells[7].Selected = true;
                                //GridMatReq.CurrentCell = GridMatReq.CurrentRow.Cells[7];


                                if (txtRemarks.Text == "")
                                {
                                    txtRemarks.Text = SW.SWGet_Name("Remarks", "Tbl_JobCard", "JobCardNo", FrmView.listvar.ToString());
                                }
                                //  GridMatReq.Rows[i].Cells[10].Value = SW.SWGet_Name("Remarks","Tbl_JobCard","JobCardNo",DTSubAssembly.Rows[i]["JobCardNo"].ToString());
                                ///  LocType = SW.SWGet_Name("LocationType", "ViwJobCard", "SubAssJobCardNo", DTSubAssembly.Rows[i]["JobCardNo"].ToString());

                                LocType = SW.SWGet_NameTwo("LocationCode", "T002_ToolFlowProcessInner", "ItemCode", FrmView.ListSubVar1.ToString(), "FirstOpeartion", "1");


                                if (LocType.ToUpper() == "INHOUSE")
                                {
                                    GridMatReq.CurrentRow.Cells[9].Value = "InHouse";
                                }
                                else if (LocType.ToUpper() == "SUBCONTRACTOR")
                                {
                                    GridMatReq.CurrentRow.Cells[9].Value = "SubContractor";
                                }
                                else
                                {
                                    GridMatReq.CurrentRow.Cells[9].Value = "Both";
                                }
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "Job":
                        int RowCount = GridMatReq.RowCount;
                        if ((GridMatReq.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GridMatReq, Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value), FrmView.ListSubVar, 0, 3))
                            {
                                RowCount = GridMatReq.RowCount;
                                GridMatReq.Rows.Add();
                                GridMatReq.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridMatReq.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                //GridMatReq.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("TypeName", "ViwMaterial", "PartNo", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GridMatReq.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GridMatReq.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                GridMatReq.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar4;
                                GridMatReq.Rows[RowCount - 1].Cells[8].Selected = true;
                                GridMatReq.Rows[RowCount - 1].Cells[9].Value = SW.SWGet_NameTwo("TypeName", "Tbl_FlowProcessDt", "PartNo", FrmView.ListSubVar1,"OpNo","10");
                                GridMatReq.CurrentCell = GridMatReq.Rows[RowCount - 1].Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridMatReq, Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value), FrmView.ListSubVar, 0, 3))
                            {
                                GridMatReq.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GridMatReq.Rows[RowCount - 1].Cells[1].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                //GridMatReq.Rows[RowCount - 1].Cells[2].Value = SW.SWGet_Name("TypeName", "ViwMaterial", "PartNo", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GridMatReq.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GridMatReq.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GridMatReq.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                GridMatReq.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar4;
                                GridMatReq.Rows[RowCount - 1].Cells[9].Value = SW.SWGet_NameTwo("TypeName", "Tbl_FlowProcessDt", "PartNo", FrmView.ListSubVar1, "OpNo", "10");
                                GridMatReq.CurrentRow.Cells[8].Selected = true;
                                GridMatReq.CurrentCell = GridMatReq.CurrentRow.Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "SFMat":
                        RowCount = GrdReqItem.RowCount;
                        if ((GrdReqItem.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdReqItem, FrmView.listvar, FrmView.ListSubVar, 0, 2))
                            {
                                RowCount = GrdReqItem.RowCount;
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdReqItem.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdReqItem.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdReqItem.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GrdReqItem.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                ////GrdReqItem.Rows[RowCount - 1].Cells[5].Value = GridMatReq.CurrentRow.Cells[7].Value;
                                //string jobKey = TxtLocationCode.Text + TxtJobInitNo.Text;
                                //var bomQty = SW.SWGet_Name("BOMQty", "Tbl_JobInitiationdt", "JobInitiationNo", jobKey);

                                //// Assign to the last row, 6th column (Index 5)
                                //GrdReqItem.Rows[RowCount - 1].Cells[5].Value = bomQty;

                              

                               // string jobKey = TxtLocationCode.Text + TxtJobInitNo.Text;
                                string jobKey =  TxtJobInitNo.Text;
                                var bomQty = SW.SWGet_Name("BOMQty", "Tbl_JobInitiationdt", "JobInitiationNo", jobKey);

                                // 1. Convert the result to a double safely
                                double numericQty = 0;
                                if (bomQty != null && double.TryParse(bomQty.ToString(), out numericQty))
                                {
                                    // 2. Math.Ceiling rounds UP (0.133 -> 1.0, 0.1 -> 1.0)
                                    // 3. Convert to (int) to remove the .0 decimal
                                    GrdReqItem.Rows[RowCount - 1].Cells[5].Value = (int)Math.Ceiling(numericQty);
                                }
                                else
                                {
                                    // Fallback if the database value is empty or not a number
                                    GrdReqItem.Rows[RowCount - 1].Cells[5].Value = 0;
                                }
                                GrdReqItem.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                GrdReqItem.Rows[RowCount - 1].Cells[8].Selected = true;
                                GrdReqItem.CurrentCell = GrdReqItem.Rows[RowCount - 1].Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("Item Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdReqItem, FrmView.listvar, FrmView.ListSubVar, 0, 2))
                            {
                                GrdReqItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdReqItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdReqItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdReqItem.CurrentRow.Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar1);
                                GrdReqItem.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                ////GrdReqItem.CurrentRow.Cells[5].Value = GridMatReq.CurrentRow.Cells[7].Value;
                                //string jobKey = TxtLocationCode.Text + TxtJobInitNo.Text;
                                //var bomQty = SW.SWGet_Name("BOMQty", "Tbl_JobInitiationdt", "JobInitiationNo", jobKey);

                                //// Assign to the last row, 6th column (Index 5)
                                //GrdReqItem.CurrentRow.Cells[5].Value = bomQty;
                                //string jobKey = TxtLocationCode.Text + TxtJobInitNo.Text;
                                string jobKey =  TxtJobInitNo.Text;
                               
                                object bomQtyRaw = SW.SWGet_Name("BOMQty", "Tbl_JobInitiationdt", "JobInitiationNo", jobKey);

                                if (bomQtyRaw != null && bomQtyRaw != DBNull.Value)
                                {
                                    double qtyValue;
                                    // Attempt to convert the value to a double
                                    if (double.TryParse(bomQtyRaw.ToString(), out qtyValue))
                                    {
                                        // Math.Ceiling ensures 0.1 becomes 1.0
                                        // (int) converts the 1.0 back to a whole number
                                        int roundedQty = (int)Math.Ceiling(qtyValue);
                                        GrdReqItem.CurrentRow.Cells[5].Value = roundedQty;
                                    }
                                }
                                else
                                {
                                    GrdReqItem.CurrentRow.Cells[5].Value = 0;
                                }
                                GrdReqItem.CurrentRow.Cells[6].Value = FrmView.ListSubVar3;
                                GrdReqItem.CurrentRow.Cells[8].Selected = true;
                                GrdReqItem.CurrentCell = GrdReqItem.CurrentRow.Cells[8];
                            } 
                            else
                            {
                                MessageBox.Show("Item Already Exists", SW.strCompanyName);
                            }
                        }
                        DisplayStockQty();
                        CalculateStk();
                        break;

                    case "Material":
                        RowCount = GrdReqItem.RowCount;
                        if ((GrdReqItem.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdReqItem, Convert.ToString(GrdReqItem.CurrentRow.Cells[0].Value), FrmView.ListSubVar, 0, 4))
                            {
                                RowCount = GrdReqItem.RowCount;
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdReqItem.Rows[RowCount - 1].Cells[1].Value = SW.SWGet_Name("GroupName", "Tbl_Group", "GroupCode", FrmView.listvar);
                                GrdReqItem.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdReqItem.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar);
                                GrdReqItem.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GrdReqItem.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                ChkRMCalculation();
                                DisplayStockQty();
                                GrdReqItem.Rows[RowCount - 1].Cells[5].Selected = true;
                                GrdReqItem.CurrentCell = GrdReqItem.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GridMatReq, Convert.ToString(GrdReqItem.CurrentRow.Cells[0].Value), FrmView.ListSubVar, 0, 4))
                            {
                                GrdReqItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GridMatReq.CurrentRow.Cells[1].Value = SW.SWGet_Name("GroupName", "Tbl_Group", "GroupCode", FrmView.listvar);
                                GrdReqItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdReqItem.CurrentRow.Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar);
                                GrdReqItem.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GrdReqItem.CurrentRow.Cells[7].Value = FrmView.ListSubVar2;
                                ChkRMCalculation();
                                DisplayStockQty();
                                GrdReqItem.CurrentRow.Cells[5].Selected = true;
                                GrdReqItem.CurrentCell = GrdReqItem.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "BItem":
                        RowCount = GridMatReq.RowCount;
                        if ((GridMatReq.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridMatReq, FrmView.listvar, 3))
                            {
                                RowCount = GridMatReq.RowCount;
                                GridMatReq.Rows.Add();
                                GridMatReq.Rows[RowCount - 1].Cells[3].Value = FrmView.listvar;
                                GridMatReq.Rows[RowCount - 1].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GridMatReq.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar;
                                GridMatReq.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar1;
                                GridMatReq.Rows[RowCount - 1].Cells[9].Value = "InHouse";
                                GridMatReq.Rows[RowCount - 1].Cells[6].Selected = true;
                                GridMatReq.CurrentCell = GridMatReq.Rows[RowCount - 1].Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("Item Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridMatReq, FrmView.listvar, 3))
                            {
                                GridMatReq.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GridMatReq.CurrentRow.Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GridMatReq.CurrentRow.Cells[5].Value = FrmView.ListSubVar;
                                GridMatReq.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                                GridMatReq.CurrentRow.Cells[9].Value = "InHouse";
                                GridMatReq.CurrentRow.Cells[6].Selected = true;
                                GridMatReq.CurrentCell = GrdReqItem.CurrentRow.Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("Item Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Item":
                        RowCount = GrdReqItem.RowCount;
                        if ((GrdReqItem.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdReqItem, FrmView.ListSubVar1, 2))
                            {
                                RowCount = GrdReqItem.RowCount;
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdReqItem.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdReqItem.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdReqItem.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                GrdReqItem.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                                DisplayStockQty();
                                GrdReqItem.Rows[RowCount - 1].Cells[5].Selected = true;
                                GrdReqItem.CurrentCell = GrdReqItem.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("Material Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdReqItem, FrmView.ListSubVar1, 2))
                            {
                                GrdReqItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdReqItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdReqItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdReqItem.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                GrdReqItem.CurrentRow.Cells[7].Value = FrmView.ListSubVar3;
                                DisplayStockQty();
                                GrdReqItem.CurrentRow.Cells[5].Selected = true;
                                GrdReqItem.CurrentCell = GrdReqItem.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("Material Already Exists", SW.strCompanyName);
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

        public void DisplayDtTable(string FlagType, string ReqNo)
        {
            try
            {
                DataTable DtGrd = new DataTable();
                DtGrd = BL.MatReqselect(FlagType, ReqNo,"","","","","","");
                if (DtGrd.Rows.Count > 0)
                {
                    if (CmbReqType.Text != "Process Request")
                    {
                        GridMatReq.Rows.Clear();
                        for (int i = 0; i < DtGrd.Rows.Count; i++)
                        {
                            GridMatReq.Rows.Add();
                            if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                            {
                                GridMatReq.Rows[i].Cells[0].Value = DtGrd.Rows[i]["JobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                                if (Convert.ToString(DtGrd.Rows[i]["JobCardDate"]) == "")
                                {
                                    GridMatReq.Rows[i].Cells[1].Value = "";
                                }
                                else
                                {
                                    GridMatReq.Rows[i].Cells[1].Value = (Convert.ToDateTime(DtGrd.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy"));
                                }
                            }
                            if (CmbReqType.Text == "Discrete")
                            {

                                GridMatReq.Rows[i].Cells[0].Value = DtGrd.Rows[i]["JobCardNo"].ToString();
                                if (Convert.ToString(DtGrd.Rows[i]["JobCardDate"]) == "")
                                {
                                    GridMatReq.Rows[i].Cells[1].Value = "";
                                }
                                else
                                {
                                    GridMatReq.Rows[i].Cells[1].Value = (Convert.ToDateTime(DtGrd.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy"));
                                }
                            }

                            GridMatReq.Rows[i].Cells[2].Value = DtGrd.Rows[i]["Type"].ToString();
                            GridMatReq.Rows[i].Cells[3].Value = DtGrd.Rows[i]["ItemCode"].ToString();
                            GridMatReq.Rows[i].Cells[4].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GridMatReq.Rows[i].Cells[5].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GridMatReq.Rows[i].Cells[6].Value = DtGrd.Rows[i]["Qty"].ToString();
                            GridMatReq.Rows[i].Cells[7].Value = DtGrd.Rows[i]["UOM"].ToString();
                            GridMatReq.Rows[i].Cells[8].Value = DtGrd.Rows[i]["PartType"].ToString();
                            GridMatReq.Rows[i].Cells[9].Value = DtGrd.Rows[i]["ReqFor"].ToString();
                            GridMatReq.Rows[i].Cells[11].Value = DtGrd.Rows[i]["Remarks"].ToString();

                        }
                    }
                    else
                    {
                        GridMatReq1.Rows.Clear();
                        for (int i = 0; i < DtGrd.Rows.Count; i++)
                        {
                            GridMatReq1.Rows.Add();
                            GridMatReq1.Rows[i].Cells[3].Value = DtGrd.Rows[i]["ItemCode"].ToString();
                            GridMatReq1.Rows[i].Cells[4].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GridMatReq1.Rows[i].Cells[5].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DtGrd.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                            GridMatReq1.Rows[i].Cells[6].Value = DtGrd.Rows[i]["Qty"].ToString();
                            GridMatReq1.Rows[i].Cells[7].Value = DtGrd.Rows[i]["UOM"].ToString();
                            GridMatReq1.Rows[i].Cells[8].Value = DtGrd.Rows[i]["ProductionQty"].ToString();
                            GridMatReq1.Rows[i].Cells[9].Value = "NOS";
                            GridMatReq1.Rows[i].Cells[11].Value = DtGrd.Rows[i]["ReqFor"].ToString();
                            GridMatReq1.Rows[i].Cells[13].Value = DtGrd.Rows[i]["Remarks"].ToString();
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

        public void DisplayInnerTable(string FlagType, string ReqNo)
        {
            try
            {
                DtData1 = BL.MatReqselect(FlagType, ReqNo,"","","","","","");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        public void DisplayHeaderTable(string FlagType, string ReqNo)
        {
            try
            {
                DataTable DtInnGRd = new DataTable();
                DtInnGRd = BL.MatReqselect(FlagType, ReqNo,"","","","","","");
                if (DtInnGRd.Rows.Count > 0)
                {
                    for (int i = 0; i < DtInnGRd.Rows.Count; i++)
                    {
                        txtReqBy.Text = DtInnGRd.Rows[i]["ReqBy"].ToString();
                        txtAppvBy.Text = DtInnGRd.Rows[i]["ApproveBy"].ToString();
                        if (Convert.ToString(DtInnGRd.Rows[i]["ReqDt"]) == "")
                        {
                            txtDt.Text = "";
                        }
                        else
                        {
                            txtDt.Text = (Convert.ToDateTime(DtInnGRd.Rows[i]["ReqDt"]).ToString("dd/MM/yyyy"));
                        }
                        if (Convert.ToString(DtInnGRd.Rows[i]["EndBit"]).ToString() == "1")
                        {
                            ChkEndBit.Checked = true;
                        }
                        else
                        {
                            ChkEndBit.Checked = false;
                        }
                        if (Convert.ToString(DtInnGRd.Rows[i]["NPD"]).ToString() == "1")
                        {
                            ChkNPD.Checked = true;
                        }
                        else
                        {
                            ChkNPD.Checked = false;
                        }
                        txtRemarks.Text = DtInnGRd.Rows[i]["Remarks"].ToString();
                        CmbReqType.Text = DtInnGRd.Rows[i]["RequestType"].ToString();
                        if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                        {
                            //TxtJobInitNo.Text = DtInnGRd.Rows[i]["JobInitiationNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                            TxtJobInitNo.Text = DtInnGRd.Rows[i]["JobInitiationNo"].ToString();



                            if (Convert.ToString(DtInnGRd.Rows[i]["JobInitiationDate"]) == "")
                            {
                                TxtJobIniDate.Text = "";
                            }
                            else
                            {
                                TxtJobIniDate.Text = (Convert.ToDateTime(DtInnGRd.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy"));
                            }
                        }
                        else if (CmbReqType.Text == "Process Request")
                        {
                            TxtJobInitNo.Text = DtInnGRd.Rows[i]["JobInitiationNo"].ToString();
                            if (Convert.ToString(DtInnGRd.Rows[i]["JobInitiationDate"]) == "")
                            {
                                TxtJobIniDate.Text = "";
                            }
                            else
                            {
                                TxtJobIniDate.Text = (Convert.ToDateTime(DtInnGRd.Rows[i]["JobInitiationDate"]).ToString("dd/MM/yyyy"));
                            }
                        }

                        if (CmbReqType.Text == "Discrete")
                        {
                            GridMatReq1.Visible = false;
                            GridMatReq.Visible = true;
                            label7.Visible = false;
                            label14.Visible = false;
                            label11.Visible = false;
                            TxtJobInitNo.Visible = false;
                            label15.Visible = false;
                            label13.Visible = false;
                            TxtJobIniDate.Visible = false;
                            dateTimePicker1.Visible = false;
                            GridMatReq.Columns[0].Visible = true;
                            GridMatReq.Columns[1].Visible = true;
                            GridMatReq.Columns[6].HeaderText = "JobCard Qty";
                        }
                        else if (CmbReqType.Text == "Process Request")
                        {
                            GridMatReq1.Visible = true;
                            GridMatReq.Visible = false;
                            label7.Visible = true;
                            label14.Visible = true;
                            label11.Visible = false;
                            TxtJobInitNo.Visible = true;
                            label15.Visible = false;
                            label13.Visible = false;
                            TxtJobIniDate.Visible = true;
                            dateTimePicker1.Visible = false;
                            LblJobDt.Visible = false;
                            GridMatReq1.Columns[6].HeaderText = "Quantity";
                        }
                        else
                        {
                            GridMatReq1.Visible = false;
                            GridMatReq.Visible = true;
                            label7.Visible = false;
                            label14.Visible = false;
                            label11.Visible = false;
                            TxtJobInitNo.Visible = false;
                            label15.Visible = false;
                            label13.Visible = false;
                            TxtJobIniDate.Visible = false;
                            dateTimePicker1.Visible = false;
                            LblJobDt.Visible = false;
                            GridMatReq.Columns[0].Visible = false;
                            GridMatReq.Columns[1].Visible = false;
                            GridMatReq.Columns[6].HeaderText = "Quantity";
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void InsertTable(string FlagType)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGenNew();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ReqNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("JobCardDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("ProductionQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReqFor", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("PartType", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData.Columns.Add(new DataColumn("MaterialType", typeof(int)));

                if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                {
                    for (int i = 0; i < GridMatReq.RowCount - 1; i++)
                    {

                        String Location = TxtJobInitNo.Text.Substring(0, 5);
                        DRow = DtData.NewRow();
                        DRow["ReqNo"] = Convert.ToString(com);
                       // DRow["JobCardNo"] = Convert.ToString(TxtLocationCode.Text + GridMatReq.Rows[i].Cells[0].Value);
                        DRow["JobCardNo"] = Convert.ToString(Location + GridMatReq.Rows[i].Cells[0].Value);
                        DRow["JobCardDate"] = Convert.ToString(GridMatReq.Rows[i].Cells[1].Value);
                        DRow["Type"] = Convert.ToString(GridMatReq.Rows[i].Cells[2].Value);
                        DRow["ItemCode"] = Convert.ToString(GridMatReq.Rows[i].Cells[3].Value);
                        DRow["Qty"] = Convert.ToDouble(GridMatReq.Rows[i].Cells[6].Value);
                        DRow["UOM"] = Convert.ToString(GridMatReq.Rows[i].Cells[7].Value);
                        DRow["PartType"] = Convert.ToString(GridMatReq.Rows[i].Cells[8].Value);
                        DRow["ReqFor"] = Convert.ToString(GridMatReq.Rows[i].Cells[9].Value);
                        DRow["Remarks"] = Convert.ToString(GridMatReq.Rows[i].Cells[11].Value);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                else if (CmbReqType.Text == "Process Request")
                {
                    for (int i = 0; i < GridMatReq1.RowCount - 1; i++)
                    {
                        DRow = DtData.NewRow();
                        DRow["ReqNo"] = Convert.ToString(com);
                        DRow["ItemCode"] = Convert.ToString(GridMatReq1.Rows[i].Cells[3].Value);
                        DRow["Qty"] = Convert.ToDouble(GridMatReq1.Rows[i].Cells[6].Value);
                        DRow["UOM"] = Convert.ToString(GridMatReq1.Rows[i].Cells[7].Value);
                        DRow["ProductionQty"] = Convert.ToString(GridMatReq1.Rows[i].Cells[8].Value);
                        DRow["ReqFor"] = Convert.ToString(GridMatReq1.Rows[i].Cells[11].Value);
                        DRow["Remarks"] = Convert.ToString(GridMatReq1.Rows[i].Cells[13].Value);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                else
                {
                    for (int i = 0; i < GridMatReq.RowCount - 1; i++)
                    {
                        DRow = DtData.NewRow();
                        DRow["ReqNo"] = Convert.ToString(com);
                        DRow["JobCardNo"] = Convert.ToString(GridMatReq.Rows[i].Cells[0].Value);
                        DRow["JobCardDate"] = Convert.ToString(GridMatReq.Rows[i].Cells[1].Value);
                        DRow["Type"] = Convert.ToString(GridMatReq.Rows[i].Cells[2].Value);
                        DRow["ItemCode"] = Convert.ToString(GridMatReq.Rows[i].Cells[3].Value);
                        DRow["Qty"] = Convert.ToDouble(GridMatReq.Rows[i].Cells[6].Value);
                        DRow["UOM"] = Convert.ToString(GridMatReq.Rows[i].Cells[7].Value);
                        DRow["PartType"] = Convert.ToString(GridMatReq.Rows[i].Cells[8].Value);
                        DRow["ReqFor"] = Convert.ToString(GridMatReq.Rows[i].Cells[9].Value);
                        DRow["Remarks"] = Convert.ToString(GridMatReq.Rows[i].Cells[11].Value);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                String sChkEndBitFlag;
                if (ChkEndBit.Checked == true)
                {
                    sChkEndBitFlag = "1";
                }
                else
                {
                    sChkEndBitFlag = "0";
                }
                String sChkNPDFlag;
                if (ChkNPD.Checked == true)
                {
                    sChkNPDFlag = "1";
                }
                else
                {
                    sChkNPDFlag = "0";
                }
                DtAllocate1 = DtData1;
                string JobInitNo;
                if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                {
                    //JobInitNo = TxtLocationCode.Text + TxtJobInitNo.Text;
                    JobInitNo =  TxtJobInitNo.Text;
                }
                else if (CmbReqType.Text == "Process Request")
                {
                    JobInitNo = TxtJobInitNo.Text;
                }
                else
                {
                    JobInitNo = "";
                }

                DtInsert = BL.MatReqHd(com.ToString(), txtAccyr.Text, txtDt.Text, txtReqBy.Text, txtAppvBy.Text, sChkEndBitFlag, sChkNPDFlag, txtRemarks.Text,
                txtReqNo.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1,
                TxtLocationCode.Text, JobInitNo, TxtJobIniDate.Text, CmbReqType.Text);
               
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        //ShowRpt();
                        FrmRptView frmrep = new FrmRptView("Reports\\MaterialRequest.rpt", ("({Tbl_MatReqHd.ReqNo} = '") + com + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                    DtData1.Rows.Clear();
                    DtData.Rows.Clear();
                    GrdReqItem.Rows.Clear(); 
                    GridMatReq.Rows.Clear();
                    GridMatReq1.Rows.Clear();      
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Material Request");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    CmbReqType.Text = "General Request";
                    GrdReqItem.Focus();
                    //FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    txtReqBy.Text = MdlAuto.StrUserName;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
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

        private void DeleteTable(String FlagType)
        {
            try
            {
                DataTable DtDelete = new DataTable();
                DtDelete = BL.MatReqselect(FlagType, txtReqNo.Text + "/" + txtAccyr.Text, "", "", "", "", "", "");

                ErrorResult = BL.checkErrorinDatatable(DtDelete);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtDelete.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void txtReqBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        Callsearch("Employee");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
            //        FrmV.Show(this);
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}  
        }

        private void txtReqBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Employee");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
            //    FrmV.Show(this);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}  
        }

        private void txtAppvBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employ");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Employ");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                    FrmV.Show(this);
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

        private void txtReqNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtReqBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Employee");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
            //        FrmV.Show(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}  
        }

        private void txtAppvBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employ");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void txtDt_KeyPress(object sender, KeyPressEventArgs e)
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
                //        SW.SWDate(keyascii, txtDt);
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

        private void txtReqNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtReqNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_MatReqHd", "ReqNo", txtReqNo.Text + "/" + txtAccyr.Text) == false)
                        {
                            txtReqNo.Text = "";
                            txtReqNo.Focus();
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

        private void txtReqBy_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(lbls3, label2, 0);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}  
        }

        private void txtReqBy_Leave(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (txtDt.Text.Length < 10)
                {
                    SW.IsDate(txtDt.Text);
                    txtDt.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtAppvBy, label2, 1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_Leave(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GridMatReq_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridMatReq.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                //ChkReqQtyValidate();
                //if (GridMatReq.CurrentCell.ColumnIndex == 5 || GridMatReq.CurrentCell.ColumnIndex == 6 || GridMatReq.CurrentCell.ColumnIndex == 7 || GridMatReq.CurrentCell.ColumnIndex == 8)
                //{
                //    CalculateReqQty();
                //}

                // Modified BY HEMADEVI A
                //if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                //{
                //    GridMatReq.CurrentRow.Cells[5].ReadOnly = true;
                //}
                if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                {
                    GridMatReq.CurrentRow.Cells[6].ReadOnly = false;
                }
                else
                {
                    GridMatReq.CurrentRow.Cells[6].ReadOnly = false;
                }
                ChkReqQtyValidate();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GridMatReq_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridMatReq.CurrentCell.ColumnIndex == 0)
                {
                    LblDelRow.Visible = false;
                    LblInsRow.Visible = false;
                    
                }
                ChkReqQtyValidate();
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMatReq_Load(object sender, EventArgs e)
        {
            try
            {
               // CodeGen();
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdReqItem);
                SW.SWRowHeaderNo(GrdReqItem);
                SW.SWGridColor(GridMatReq);
                SW.SWRowHeaderNo(GridMatReq);
                SW.SetFunctionalrights("Production", "Material Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GridMatReq.Focus();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }

                DtData1.Columns.Add("ReqNo", typeof(String));
                DtData1.Columns.Add("JobCardNo", typeof(String));
                DtData1.Columns.Add("ItemCode", typeof(String));
                DtData1.Columns.Add("GroupCode", typeof(String));
                DtData1.Columns.Add("GroupName", typeof(String));
                DtData1.Columns.Add("InnerItemCode", typeof(String));
                DtData1.Columns.Add("InnerItemName", typeof(String));
                DtData1.Columns.Add("ReqQty", typeof(String));
                DtData1.Columns.Add("UOM", typeof(String));
                DtData1.Columns.Add("StockInHand", typeof(String));
                DtData1.Columns.Add("Remarks", typeof(String));
                DtData1.Columns.Add("SINO", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));
                DtData1.Columns.Add("ReserveQty", typeof(String));
                DtData1.Columns.Add("MaterialType", typeof(String));

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                CmbReqType.Text = "General Request";
                txtReqBy.Text = MdlAuto.StrUserName;
                GridMatReq1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void FrmMatReq_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DisplayStockQtyPRoject()
        {
            try
            {
                String JobCardNo, ItemCode, GroupCode, MatCode;
                //String CustCode, StrSql, WOType;
                Double StkQty;
                StkQty = 0;
                for (int i = 0; i < GrdReqItem.RowCount; i++)
                {
                    JobCardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                    ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                    GroupCode = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                    MatCode = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);


                    DataTable DtStk = new DataTable();
                    StkQty = 0;

                    String Location = TxtJobInitNo.Text.Substring(0, 5);
                   // string JobCardType = SW.SWGet_Name("JobCardType", "ViwJobcard", "JobCardNo", TxtLocationCode.Text + JobCardNo);
                    string JobCardType = SW.SWGet_Name("JobCardType", "ViwJobcard", "JobCardNo", Location + JobCardNo);

                  //  string custcode = SW.SWGet_Name("custcode", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + JobCardNo);
                    string custcode = SW.SWGet_Name("custcode", "Tbl_JobCard", "JobCardNo", Location + JobCardNo);
                    if (JobCardType == "Labour")
                    {
                        DtStk = BL.MatReqselect("MainStock", "", TxtLocationCode.Text, "", MatCode, "", "Labour", custcode);
                    }
                    else
                    {
                        DtStk = BL.MatReqselect("MainStock", "", TxtLocationCode.Text, "", MatCode, "", "", "");
                    }
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();


                    DtStk.Rows.Clear();
                    StkQty = 0;
                    DtStk = BL.MatReqselect("ReserveStock", MatCode, TxtLocationCode.Text, "", MatCode, "", "", "");
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();


                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayStockQty()
        {
            try
            {
                String JobCardNo, ItemCode, GroupCode, MatCode;
                //String CustCode, StrSql, WOType;
                String EqualItemCode;
                Double StkQty;
                StkQty = 0;
                for (int i = 0; i < GrdReqItem.RowCount; i++)
                {
                    JobCardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                    ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                    GroupCode = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                    MatCode = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);


                    DataTable DtStk = new DataTable();
                    StkQty = 0;

                    String Location = TxtJobInitNo.Text.Substring(0, 5);
                    //string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + JobCardNo);
                    string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", Location + JobCardNo);
                    string custcode = SW.SWGet_Name("custcode", "Tbl_JobCard", "JobCardNo", Location + JobCardNo);
                   // string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", TxtLocationCode.Text + JobCardNo, "ItemCode", MatCode);
                    string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", Location + JobCardNo, "ItemCode", MatCode);
                    
                    if (MaterialType == "")
                    {
                       // EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", TxtLocationCode.Text + JobCardNo);
                        EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", Location + JobCardNo);
                      
                        if (EqualItemCode != "")
                        {
                            MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", Location + JobCardNo, "EqualItemCode", MatCode);
                        }
                    }
                    if (JobCardType == "Labour")
                    {
                        DtStk = BL.MatReqselect("MainStock", "", TxtLocationCode.Text, "", MatCode, MaterialType, JobCardType, custcode);
                    }
                    else
                    {
                        DtStk = BL.MatReqselect("MainStock", "", TxtLocationCode.Text, "", MatCode, MaterialType, JobCardType, custcode);
                    }
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();


                    //DtStk.Rows.Clear();
                    //StkQty = 0;
                    //DtStk = BL.MatReqselect("ReserveStock", MatCode, TxtLocationCode.Text, "", MatCode, "", "", "");
                    //if (DtStk.Rows.Count > 0)
                    //{
                    //    if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                    //    {
                    //        StkQty = 0;
                    //    }
                    //    else
                    //    {
                    //        StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                    //    }
                    //}
                    //GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();


                    #region Old Code

                    //}
                    //else
                    //{
                    //    WOType = SW.SWGet_Name("WoType", "Tbl_JobCard", "JobCardNo", JobCardNo);
                    //    if (WOType == "Service Order")
                    //    {
                    //        con = SW.SwotConnection();
                    //        DataSet ds = new DataSet();
                    //        CustCode = SW.SWGet_Name("CustomerCode", "Tbl_JobCard", "JobCardNo", JobCardNo);
                    //        StrSql = "Select Sum(Qty) Qty from Tbl_CustMatStock where CustCode='" + CustCode + "' and InnerItemCode='" + MatCode + "' and round(Qty,0)>=1";
                    //        SDA = new SqlDataAdapter(StrSql, con);
                    //        SDA.Fill(ds, "Tbl_CustMatStock");
                    //        int row = ds.Tables[0].Rows.Count;
                    //        for (int j = 0; j < row; j++)
                    //        {
                    //            if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
                    //            {
                    //                StkQty = 0;
                    //            }
                    //            else
                    //            {
                    //                StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
                    //            }
                    //        }
                    //    }
                    //    else if (WOType == "Sale Order" || WOType == "Work Order")
                    //    {
                    //        con = SW.SwotConnection();
                    //        DataSet ds = new DataSet();
                    //        StrSql = "Select Sum(Quantity) Qty from Tbl_GrnMatStock where  InnerItemCode='" + MatCode + "' and round(Quantity,0)>=1";
                    //        SDA = new SqlDataAdapter(StrSql, con);
                    //        SDA.Fill(ds, "Tbl_GrnMatStock");
                    //        int row = ds.Tables[0].Rows.Count;
                    //        for (int j = 0; j < row; j++)
                    //        {
                    //            if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
                    //            {
                    //                StkQty = 0;
                    //            }
                    //            else
                    //            {
                    //                StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
                    //            }
                    //        }
                    //    }
                    //    GrdReqItem.Rows[i].Cells[6].Value = StkQty.ToString();
                    //}

                    #endregion

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtAccyr_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GridMatReq_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridMatReq, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (CmbReqType.Text == "Shearing Request")
                    {
                        if (GridMatReq.CurrentCell.ColumnIndex == 3)
                        {
                            Callsearch("BItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                            e.SuppressKeyPress = false;
                        }
                    }
                    if (CmbReqType.Text == "Discrete")
                    {
                        if (GridMatReq.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("JobcardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, ItemCode;
                    String Location = TxtJobInitNo.Text.Substring(0, 5);
                    JobCardNo = Convert.ToString(Location + GridMatReq.CurrentRow.Cells[0].Value);
                    ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                    SW.STRowDelete(GridMatReq);
                    InnerDataDelF2(DtData1, JobCardNo, ItemCode);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridMatReq.Rows.Insert(GridMatReq.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GridMatReq);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GridMatReq_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbReqType.Text == "Shearing Request")
                {
                    if (GridMatReq.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("BItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
                    }
                }
                if (CmbReqType.Text == "Discrete")
                {
                    if (GridMatReq.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("JobcardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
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

        private void GridMatReq_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridMatReq);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GridMatReq_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridMatReq.CurrentCell.ColumnIndex == 10)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (CmbReqType.Text == "General Request" )
                        {
                            MainVisibleStatus("Disable");
                            TxtJobCardNo.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value));
                            TxtJobCardDate.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value));
                            TxtItemCode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value));

                            String Location = TxtJobInitNo.Text.Substring(0, 5);
                         
                            Double Qty, BOMQtyd, BOMNCPBQd = 0.00;  
                            Qty = Convert.ToDouble(GridMatReq.CurrentRow.Cells[6].Value);
                            String BOMQty,BOMNCPBQ = "";

                            #region Old Code


                            //if (Convert.ToString(GridMatReq.CurrentRow.Cells[7].Value) == "BOM")
                            //{

                            //DataTable DT = new DataTable();
                            //DT = BL.MatReqselect("RequiredItem", Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            //GrdReqItem.Rows.Clear();
                            //for (int i = 0; i < DT.Rows.Count; i++)
                            //{
                            //    GrdReqItem.Rows.Add();
                            //    GrdReqItem.Rows[i].Cells[0].Value = DT.Rows[i]["GroupCode"].ToString();
                            //    GrdReqItem.Rows[i].Cells[1].Value = DT.Rows[i]["GroupName"].ToString();
                            //    GrdReqItem.Rows[i].Cells[2].Value = DT.Rows[i]["GrdItemCode"].ToString();
                            //    GrdReqItem.Rows[i].Cells[3].Value = DT.Rows[i]["GrdItemName"].ToString();
                            //    Double Norms = 0.0;
                            //    Norms = Convert.ToDouble(DT.Rows[i]["Norms"].ToString());
                            //    GrdReqItem.Rows[i].Cells[4].Value = Math.Round(Qty * Norms).ToString();
                            //    GrdReqItem.Rows[i].Cells[5].Value = DT.Rows[i]["UOM"].ToString();
                            //}

                            #endregion

                            DataTable DT = new DataTable();
                            //DT = BL.MatReqselectPending("FillJobInitiationItem", TxtLocationCode.Text + "" + TxtJobInitNo.Text, 
                            //    TxtLocationCode.Text + "" + TxtJobCardNo.Text,Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value), TxtLocationCode.Text, DtAllocate1, DtData1,
                            //    Convert.ToString(GridMatReq.CurrentRow.Cells[6].Value), Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));

                            DT = BL.MatReqselectPending("FillJobInitiationItem",  TxtJobInitNo.Text,
                            Location + "" + TxtJobCardNo.Text, Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value), TxtLocationCode.Text, DtAllocate1, DtData1,
                            Convert.ToString(GridMatReq.CurrentRow.Cells[6].Value), Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));

                            GrdReqItem.Rows.Clear();
                            for (int i = 0; i < DT.Rows.Count; i++)
                            {
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[i].Cells[0].Value = DT.Rows[i]["GroupCode"].ToString();
                                GrdReqItem.Rows[i].Cells[1].Value = DT.Rows[i]["GroupName"].ToString();
                                GrdReqItem.Rows[i].Cells[2].Value = DT.Rows[i]["GrdItemCode"].ToString();
                                GrdReqItem.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["GrdItemCode"].ToString());
                                GrdReqItem.Rows[i].Cells[4].Value = DT.Rows[i]["GrdItemName"].ToString();
                                GrdReqItem.Rows[i].Cells[5].Value = DT.Rows[i]["Qty"].ToString();
                                GrdReqItem.Rows[i].Cells[6].Value = DT.Rows[i]["UOM"].ToString();
                                //new
                               // GrdReqItem.Rows[i].Cells[9].Value = SW.SWGet_Name("MaterialType", "Tbl_JobInitiationDt", "JobInitiationNo", TxtLocationCode.Text+ "" +TxtJobInitNo.Text);
                                GrdReqItem.Rows[i].Cells[9].Value = SW.SWGet_Name("MaterialType", "Tbl_JobInitiationDt", "JobInitiationNo",  TxtJobInitNo.Text);
                                //end
                            }
                         DisplayStockQty();

                        }
                        if (CmbReqType.Text == "Discrete")
                        {
                            MainVisibleStatus("Disable");
                            TxtJobCardNo.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value));
                            TxtJobCardDate.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value));
                            TxtItemCode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value));
                            Double Qty, BOMQtyd, BOMNCPBQd = 0.00;
                            Qty = Convert.ToDouble(GridMatReq.CurrentRow.Cells[6].Value);
                            String BOMQty, BOMNCPBQ = "";

                            #region Old Code


                            //if (Convert.ToString(GridMatReq.CurrentRow.Cells[7].Value) == "BOM")
                            //{

                            //DataTable DT = new DataTable();
                            //DT = BL.MatReqselect("RequiredItem", Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            //GrdReqItem.Rows.Clear();
                            //for (int i = 0; i < DT.Rows.Count; i++)
                            //{
                            //    GrdReqItem.Rows.Add();
                            //    GrdReqItem.Rows[i].Cells[0].Value = DT.Rows[i]["GroupCode"].ToString();
                            //    GrdReqItem.Rows[i].Cells[1].Value = DT.Rows[i]["GroupName"].ToString();
                            //    GrdReqItem.Rows[i].Cells[2].Value = DT.Rows[i]["GrdItemCode"].ToString();
                            //    GrdReqItem.Rows[i].Cells[3].Value = DT.Rows[i]["GrdItemName"].ToString();
                            //    Double Norms = 0.0;
                            //    Norms = Convert.ToDouble(DT.Rows[i]["Norms"].ToString());
                            //    GrdReqItem.Rows[i].Cells[4].Value = Math.Round(Qty * Norms).ToString();
                            //    GrdReqItem.Rows[i].Cells[5].Value = DT.Rows[i]["UOM"].ToString();
                            //}

                            #endregion

                            String Location = TxtJobInitNo.Text.Substring(0, 5);

                            DataTable DT = new DataTable();
                            //DT = BL.MatReqselectPending("FillJobInitiationItemNEW", TxtLocationCode.Text + "" + TxtJobInitNo.Text,
                            //     TxtJobCardNo.Text, Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value), TxtLocationCode.Text, DtAllocate1, DtData1,
                            //    Convert.ToString(GridMatReq.CurrentRow.Cells[6].Value), Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));

                            DT = BL.MatReqselectPending("FillJobInitiationItemNEW", TxtJobInitNo.Text,
                                  TxtJobCardNo.Text, Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value), TxtLocationCode.Text, DtAllocate1, DtData1,
                                 Convert.ToString(GridMatReq.CurrentRow.Cells[6].Value), Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                           
                            
                            GrdReqItem.Rows.Clear();
                            for (int i = 0; i < DT.Rows.Count; i++)
                            {
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[i].Cells[0].Value = DT.Rows[i]["GroupCode"].ToString();
                                GrdReqItem.Rows[i].Cells[1].Value = DT.Rows[i]["GroupName"].ToString();
                                GrdReqItem.Rows[i].Cells[2].Value = DT.Rows[i]["GrdItemCode"].ToString();
                                GrdReqItem.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["GrdItemCode"].ToString());
                                GrdReqItem.Rows[i].Cells[4].Value = DT.Rows[i]["GrdItemName"].ToString();
                                GrdReqItem.Rows[i].Cells[5].Value = DT.Rows[i]["Qty"].ToString();
                                GrdReqItem.Rows[i].Cells[6].Value = DT.Rows[i]["UOM"].ToString();
                            }
                            //DisplayStockQty();
                        }
                        else

                        {
                            MainVisibleStatus("Disable");
                            LblJobCardNo.Visible = false;
                            TxtJobCardNo.Visible = false;
                            LblJobCardDate.Visible = false;
                            TxtJobCardDate.Visible = false;
                            TxtItemCode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value));
                            Double Qty = 0.00;
                            Qty = Convert.ToDouble(GridMatReq.CurrentRow.Cells[6].Value);
                        }
                    }
                    else if (BtnSubmit.Text == "&Update")
                    {
                        if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                        {
                            MainVisibleStatus("Disable");
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGrid(DtData1, "DtData1");
                            }
                            int Count = GridMatReq.RowCount;
                            TxtJobCardNo.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value));
                            TxtJobCardDate.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[1].Value));
                            TxtItemCode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value));
                            MainVisibleStatus("Disable");
                        }
                        else
                        {
                            MainVisibleStatus("Disable");
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGridNew(DtData1, "DtData1");
                            }
                            int Count = GridMatReq.RowCount;
                            LblJobCardNo.Visible = false;
                            TxtJobCardNo.Visible = false;
                            LblJobCardDate.Visible = false;
                            TxtJobCardDate.Visible = false;
                            TxtItemCode.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq.CurrentRow.Cells[5].Value));
                            MainVisibleStatus("Disable");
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

        private void CalculateStk()
        {
            try
            {
                for (int i = 0; i < GrdReqItem.RowCount; i++)
                {
                    Double InnReqQty = 0.00, StkInHand = 0.00;
                    InnReqQty = Convert.ToDouble(GrdReqItem.Rows[i].Cells[5].Value);
                    StkInHand = Convert.ToDouble(GrdReqItem.Rows[i].Cells[7].Value);
                    if (InnReqQty > StkInHand)
                    {
                        MessageBox.Show("Available Stock in Row No:" + (i + 1) + " is " + StkInHand, SW.strCompanyName);
                        return;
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
        private void ChkRMCalculation()
        {
            //try
            //{
            //        String JobCardNo, ItemCode, StrSql, GroupCode, MatCode;
            //        Double StkQty;
            //        StkQty = 0;
            //        for (int i = 0; i < GrdReqItem.RowCount - 1; i++)
            //        {
            //            JobCardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
            //            ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value).Trim();
            //            GroupCode = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value).Trim();
            //            MatCode = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);

            //            RMPart = SW.SWGetTblFld("PartNo", "Tbl_RawMaterialSripCal", "StripCode", MatCode, "PartNo", ItemCode, "", "");
            //            con = SW.SwotConnection();
            //            DataSet ds = new DataSet();
            //            if (RMPart == ItemCode)
            //            {
            //                StrSql = "select distinct ((a.Qty*b.Norms))as Qty from ViwMatReqPnd a,ViwBom b where substring(a.ItemCode,0,len(a.ItemCode)-Charindex('-',reverse(a.ItemCode),0)+1)='" + ItemCode + "' and a.JobCardNo='" + JobCardNo + "' and substring(a.ItemCode,0,len(a.ItemCode)-Charindex('-',reverse(a.ItemCode),0)+1)=b.ItemCode and b.MatCode='" + MatCode + "'";
            //                SDA = new SqlDataAdapter(StrSql, con);
            //            }
            //            else
            //            {
            //                StrSql = "select distinct ((a.Qty*b.Norms))as Qty from ViwMatReqPnd a,ViwBom b where substring(a.ItemCode,0,len(a.ItemCode)-Charindex('-',reverse(a.ItemCode),0)+1)='" + ItemCode + "' and a.JobCardNo='" + JobCardNo + "' and substring(a.ItemCode,0,len(a.ItemCode)-Charindex('-',reverse(a.ItemCode),0)+1)=b.ItemCode and b.MatCode='" + MatCode + "'";
            //                SDA = new SqlDataAdapter(StrSql, con);
            //            }
            //            SDA.Fill(ds);
            //            int row = ds.Tables[0].Rows.Count;
            //            for (int j = 0; j < row; j++)
            //            {
            //                if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
            //                {
            //                    StkQty = 0;
            //                }
            //                else
            //                {
            //                    StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
            //                }
            //            }
            //            GrdReqItem.Rows[i].Cells[4].Value = StkQty.ToString();
            //        }
            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        MessageBox.Show(ex.Message.ToString());
            //    }  
        }

        private void CalculateReqQty()
        {
            try
            {
                for (int i = 0; i < GridMatReq.RowCount; i++)
                {
                    Double ReqQty = 0.00;
                    ReqQty = Convert.ToDouble(GridMatReq.Rows[i].Cells[5].Value);

                    RequiredQty = 0.00;
                    con = SW.SwotConnection();
                    DataSet ds = new DataSet();
                   ///  String StrSql = "select Qty from ViwMatReqPnd where JobCardNo='" + Convert.ToString(TxtLocationCode.Text + GridMatReq.CurrentRow.Cells[0].Value) + "' and ItemCode='" + Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value) + "'";
                    String Location = TxtJobInitNo.Text.Substring(0, 5);

                    
                    //String StrSql = "select JobCardQty as  Qty from VIWMatReq where  JobInitiationNo='" + TxtLocationCode.Text + "" + TxtJobInitNo.Text + "' and  JobCardNo='" + TxtLocationCode.Text + "" + GridMatReq.Rows[i].Cells[0].Value + "' and ItemCode='" + Convert.ToString(GridMatReq.Rows[i].Cells[3].Value) + "'";

                    String StrSql = "select JobCardQty as  Qty from VIWMatReq where  JobInitiationNo='" + TxtJobInitNo.Text + "' and  JobCardNo='" + Location + "" + GridMatReq.Rows[i].Cells[0].Value + "' and ItemCode='" + Convert.ToString(GridMatReq.Rows[i].Cells[3].Value) + "'";  
                   
                    
                    SDA = new SqlDataAdapter(StrSql, con);
                    SDA.Fill(ds);
                    int row = ds.Tables[0].Rows.Count;
                    for (int j = 0; j < row; j++)
                    {
                        if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
                        {
                            RequiredQty = 0;
                        }
                        else
                        {
                            RequiredQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
                        }
                    }

                    con = SW.SwotConnection();
                    if (BtnSubmit.Text == "&Update")
                    {
                      //  String Location = TxtJobInitNo.Text.Substring(0, 5);
                        DataSet ds1 = new DataSet();
                        StrSql = "select distinct Qty from Tbl_MatReqDt where   ReqNo='" + TxtLocationCode.Text + "" + txtReqNo.Text + "/" + txtAccyr.Text + "' and  JobCardNo='" + Location + "" + GridMatReq.Rows[i].Cells[0].Value + "' and ItemCode='" + Convert.ToString(GridMatReq.Rows[i].Cells[3].Value) + "'";
                        SDA = new SqlDataAdapter(StrSql, con);
                        SDA.Fill(ds1);
                        int row1 = ds1.Tables[0].Rows.Count;
                         
                            if (ds1.Tables[0].Rows[0]["Qty"] == DBNull.Value)
                            {
                                OldQty = 0;
                            }
                            else
                            {
                                OldQty = Convert.ToDouble(ds1.Tables[0].Rows[0]["Qty"].ToString());
                            }
                         
                    }
                    if (ReqQty>(RequiredQty+OldQty) )
                    {
                        MessageBox.Show("Our Required Quantity in Row No:" + (i + 1) + " is " + RequiredQty, SW.strCompanyName);
                        GridMatReq.Rows[i].Cells[5].Value = 0.00;
                        return;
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

        private void MainVisibleStatus(String Status)
        {
            try
            {
                if (Status == "Disable")
                {
                    groupBox1.Visible = false;
                    groupBox3.Visible = false;
                    groupBox2.Visible = false;
                    GB4.Visible = true;
                    Visiblefalse();
                }
                else
                {
                    groupBox3.Visible = true;
                    GB4.Visible = false;
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;

                    Visibletrue();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void Visibletrue()
        {
            try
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

                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }
      
        private void Visiblefalse()
        {
            try
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is DateTimePicker)
                        ((DateTimePicker)ReadOblyFl).Visible = false;
                }
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (GridMatReq.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdReqItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        String Location = TxtJobInitNo.Text.Substring(0, 5);
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ReqNo"].ToString() == TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text.Trim()) & (DtData1.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(Location + GridMatReq.CurrentRow.Cells[0].Value)) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value)))
                            {
                                GrdReqItem.Rows.Add();
                                GrdReqItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                GrdReqItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["GroupName"].ToString();
                                GrdReqItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["InnerItemCode"].ToString();
                                GrdReqItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["InnerItemCode"].ToString());
                                GrdReqItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["InnerItemName"].ToString();
                                GrdReqItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdReqItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdReqItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["StockInHand"].ToString();
                                GrdReqItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["ReserveQty"].ToString();
                                GrdReqItem.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["MaterialType"].ToString();
                                GrdReqItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["Remarks"].ToString();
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

        private void FillInnerGridNew(DataTable DataTab, string st)
        {
            try
            {
                if (CmbReqType.Text != "Process Request")
                {
                    if (GridMatReq.CurrentRow.Cells[3].Value.ToString() != string.Empty)
                    {
                        string str = null;
                        str = DataTab.ToString();
                        if (st == "DtData1")
                        {
                            GrdReqItem.Rows.Clear();
                            int inti = 0;
                            int intj = 0;
                            intj = DataTab.Rows.Count;
                            int intr = 0;
                            intr = 0;
                            for (inti = 0; inti <= intj - 1; inti++)
                            {
                                if ((DtData1.Rows[inti]["ReqNo"].ToString() == TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value)))
                                {
                                    GrdReqItem.Rows.Add();
                                    GrdReqItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                    GrdReqItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["GroupName"].ToString();
                                    GrdReqItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["InnerItemCode"].ToString();
                                    GrdReqItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["InnerItemCode"].ToString());
                                    GrdReqItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["InnerItemName"].ToString();
                                    GrdReqItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                    GrdReqItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["UOM"].ToString();
                                    GrdReqItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["StockInHand"].ToString();
                                    GrdReqItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["ReserveQty"].ToString();
                                    GrdReqItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["Remarks"].ToString();
                                    intr += 1;
                                }
                            }
                        }
                    }
                }
                else
                {
                    if (GridMatReq1.CurrentRow.Cells[3].Value.ToString() != string.Empty)
                    {
                        string str = null;
                        str = DataTab.ToString();
                        if (st == "DtData1")
                        {
                            GrdReqItem.Rows.Clear();
                            int inti = 0;
                            int intj = 0;
                            intj = DataTab.Rows.Count;
                            int intr = 0;
                            intr = 0;
                            for (inti = 0; inti <= intj - 1; inti++)
                            {
                                if ((DtData1.Rows[inti]["ReqNo"].ToString() == TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GridMatReq1.CurrentRow.Cells[3].Value)))
                                {
                                    GrdReqItem.Rows.Add();
                                    GrdReqItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
                                    GrdReqItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["GroupName"].ToString();
                                    GrdReqItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["InnerItemCode"].ToString();
                                    GrdReqItem.Rows[intr].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["InnerItemCode"].ToString());
                                    GrdReqItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["InnerItemName"].ToString();
                                    GrdReqItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                    GrdReqItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["UOM"].ToString();
                                    GrdReqItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["StockInHand"].ToString();
                                    GrdReqItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["ReserveQty"].ToString();
                                    GrdReqItem.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["Remarks"].ToString();
                                    intr += 1;
                                }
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String ReqNo = Convert.ToString(TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text);
                String Location = TxtJobInitNo.Text.Substring(0, 5);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = Convert.ToString(Location + GridMatReq.CurrentRow.Cells[0].Value);
                        String ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);

                        if ((DtData1.Rows[j - 1][0].ToString() == ReqNo & DtData1.Rows[j - 1][1].ToString() == JobCardNo) & DtData1.Rows[j - 1][2].ToString() == ItemCode)
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerDataDelNew(DataTable DT1)
        {
            try
            {
                String ReqNo = Convert.ToString(TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //String JobCardNo = Convert.ToString(TxtLocationCode.Text + GridMatReq.CurrentRow.Cells[0].Value);
                        String ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);

                        if (DtData1.Rows[j - 1][0].ToString() == ReqNo & DtData1.Rows[j - 1][2].ToString() == ItemCode)
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String ItemCode)
        {
            try
            {
                String VntReqNo = Convert.ToString(TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntReqNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntReqNo & (DtData1.Rows[j - 1][2].ToString() == ItemCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdReqItem))
                {
                    //ChkReqQtyValidate();
                    if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                    {
                        InnerDataDel(DtData1);
                        int count = GrdReqItem.RowCount;
                        for (int i = 0; i < GrdReqItem.RowCount - 1; i++)
                        {
                            String com = TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text;
                            String Location = TxtJobInitNo.Text.Substring(0, 5);
                            DRow1 = DtData1.NewRow();
                            int Count = GridMatReq.CurrentCell.RowIndex + 1;
                            DRow1["ReqNo"] = Convert.ToString(com);
                            DRow1["JobCardNo"] = Convert.ToString(Location + GridMatReq.CurrentRow.Cells[0].Value);
                            DRow1["ItemCode"] = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                            DRow1["GroupCode"] = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                            DRow1["GroupName"] = Convert.ToString(GrdReqItem.Rows[i].Cells[1].Value);
                            DRow1["InnerItemCode"] = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);
                            DRow1["InnerItemName"] = Convert.ToString(GrdReqItem.Rows[i].Cells[4].Value);
                            DRow1["ReqQty"] = Convert.ToString(GrdReqItem.Rows[i].Cells[5].Value);
                            DRow1["UOM"] = Convert.ToString(GrdReqItem.Rows[i].Cells[6].Value);
                            if (GrdReqItem.Rows[i].Cells[7].Value == null)
                            {
                                GrdReqItem.Rows[i].Cells[7].Value = "0.00";
                            }
                            DRow1["StockInHand"] = Convert.ToString(GrdReqItem.Rows[i].Cells[7].Value);
                            DRow1["ReserveQty"] = Convert.ToString(GrdReqItem.Rows[i].Cells[8].Value);
                            DRow1["MaterialType"] = Convert.ToString(GrdReqItem.Rows[i].Cells[9].Value);
                            DRow1["Remarks"] = Convert.ToString(GrdReqItem.Rows[i].Cells[10].Value);
                            DRow1["SINO"] = Convert.ToInt32(i + 1);
                            DRow1["RowNo"] = Count;
                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }
                    }
                    else
                    {
                        InnerDataDelNew(DtData1);
                        int count = GrdReqItem.RowCount;
                        for (int i = 0; i < GrdReqItem.RowCount - 1; i++)
                        {
                            String com = TxtLocationCode.Text + txtReqNo.Text + "/" + txtAccyr.Text;
                            DRow1 = DtData1.NewRow();
                            int Count = GridMatReq.CurrentCell.RowIndex + 1;
                            DRow1["ReqNo"] = Convert.ToString(com);
                            DRow1["JobCardNo"] = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                            DRow1["ItemCode"] = TxtItemCode.Text;
                            DRow1["GroupCode"] = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                            DRow1["GroupName"] = Convert.ToString(GrdReqItem.Rows[i].Cells[1].Value);
                            DRow1["InnerItemCode"] = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);
                            DRow1["InnerItemName"] = Convert.ToString(GrdReqItem.Rows[i].Cells[4].Value);
                            DRow1["ReqQty"] = Convert.ToString(GrdReqItem.Rows[i].Cells[5].Value);
                            DRow1["UOM"] = Convert.ToString(GrdReqItem.Rows[i].Cells[6].Value);
                            if (GrdReqItem.Rows[i].Cells[7].Value == null)
                            {
                                GrdReqItem.Rows[i].Cells[7].Value = "0.00";
                            }
                            DRow1["StockInHand"] = Convert.ToString(GrdReqItem.Rows[i].Cells[7].Value);
                            DRow1["ReserveQty"] = Convert.ToString(GrdReqItem.Rows[i].Cells[8].Value);
                            DRow1["MaterialType"] = Convert.ToString(GrdReqItem.Rows[i].Cells[9].Value);
                            DRow1["Remarks"] = Convert.ToString(GrdReqItem.Rows[i].Cells[10].Value);
                            DRow1["SINO"] = Convert.ToInt32(i + 1);
                            DRow1["RowNo"] = Count;
                            DtData1.Rows.Add(DRow1);
                            DtAllocate1 = DtData1;
                        }
                    }
                    MainVisibleStatus("Enable");
                   /// DtData1.Rows.Clear();
                    lbldate.Visible = false;
                    LblDelRow.Visible = false;
                    LblDelRow.Visible = false;

                    foreach (DataGridViewRow dgvrow in GridMatReq.Rows)
                    {
                        GridMatReq.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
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
        private void ChkReqQtyValidate()
        {

            Double StkQty = 0; String InitiationNo = "";
            for (int i = 0; i < GridMatReq.RowCount - 1; i++)
            {

                Double JCQtyA = Convert.ToDouble(GridMatReq.Rows[i].Cells[6].Value);
                StkQty = Convert.ToDouble(GridMatReq.Rows[i].Cells[6].Value);

                if (JCQtyA > 0)
                {
                    DataTable DTJCQTY = new DataTable();
                    DTJCQTY = BL.MatReqselect("FillJobInitiation", FrmView.listvar, "", "", "", "", "", "");
                    if (DTJCQTY.Rows.Count > 0)
                    {
                        if (DTJCQTY.Rows[i]["JobCardQty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {

                        }
                        {
                            StkQty = Convert.ToDouble(DTJCQTY.Rows[i]["JobCardQty"]);
                        }
                    }

                    if (StkQty < (JCQtyA))
                    {
                        MessageBox.Show("Available Jobcard Qty :" + (i + 1) + " is " + StkQty, SW.strCompanyName);
                        GridMatReq.Rows[i].Cells[6].Value = "0.00";
                        return;
                    }
                }
            }
        }
        //private void ChkReqQtyValidate()
        //        {
                    
        //    Double StkQty = 0; String InitiationNo = "";  
        //    for (int i = 0; i < GridMatReq.RowCount - 1; i++)
        //    {
          
        //        Double JCQtyA = Convert.ToDouble(GridMatReq.CurrentRow.Cells[6].Value);
        //         StkQty = Convert.ToDouble(GridMatReq.CurrentRow.Cells[6].Value);
                 
        //        if (JCQtyA > 0)
        //        {
        //            DataTable DTJCQTY = new DataTable();
        //            DTJCQTY = BL.MatReqselect("FillJobInitiation", FrmView.listvar, "", "", "", "", "", "");
        //            if (DTJCQTY.Rows.Count > 0)
        //            {
        //                if (DTJCQTY.Rows[i]["JobCardQty"] == DBNull.Value)
        //                {
        //                    StkQty = 0;
        //                }
        //                else
        //                {
                                
        //                }
        //                {
        //                    StkQty = Convert.ToDouble(DTJCQTY.Rows[i]["JobCardQty"]);
        //                }
        //            }

        //            if (StkQty < (JCQtyA))
        //            {
        //                MessageBox.Show("Available Jobcard Qty :" + (i + 1) + " is " + StkQty, SW.strCompanyName);
        //                GridMatReq.Rows[i].Cells[6].Value = "0.00";
        //                return;
        //            }
        //        }
        //    }
        //}

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {                    
                GridMatReq.Visible = true;
                lbldate.Visible = false;
                LblDelRow.Visible = false;
                GrdReqItem.Rows.Clear();
                MainVisibleStatus("Enable");
                txtReqBy.Text = MdlAuto.StrUserName;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdReqItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                {
                    if (CmbReqType.Text == "General Request")
                    {
                        if (Convert.ToString(GridMatReq.CurrentRow.Cells[8].Value) == "BOM")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SFMat");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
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

        private void GrdReqItem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdReqItem.CurrentRow.Cells[0].ReadOnly = true;
                    LblInnHelp.Visible = true;
                }
                LblInnRowIns.Visible = true;
                if (GrdReqItem.RowCount > 1)
                {
                    LblInnRowDel.Visible = true;
                }
                else
                {
                    LblInnRowDel.Visible = false;
                }
                if (Convert.ToString(GrdReqItem.CurrentRow.Cells[0].Value) != "")
                {
                    GrdReqItem.CurrentRow.Cells[8].ReadOnly = false;
                }
                else
                {
                    GrdReqItem.CurrentRow.Cells[8].ReadOnly = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdReqItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReqItem.RowCount > 1)
                {
                    LblInnRowDel.Visible = true;
                }
                else
                {
                    LblInnRowDel.Visible = false;
                }
                LblInnHelp.Visible = false;
                LblInnRowIns.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdReqItem_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReqItem, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                    {
                        if (CmbReqType.Text == "General Request")
                        {
                            if (Convert.ToString(GridMatReq.CurrentRow.Cells[8].Value) == "Semi Finished")
                            {
                                Callsearch("SFMat");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                                FrmV.Show(this);
                            }
                            else
                            {
                                Callsearch("Material");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                        }
                    }
                    if ((int)e.KeyCode == (int)Keys.F2)
                    {
                        if (GrdReqItem.Rows.Count > 0)
                        {
                            String JobCardNo, ItemCode;
                            JobCardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
                            ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
                            SW.STRowDelete(GrdReqItem);
                            InnerDataDelF2(DtData1, JobCardNo, ItemCode);
                        }
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        if (Convert.ToString(GrdReqItem.CurrentRow.Cells[8].Value) == "Semi Finished")
                        {
                            DataGridViewRow DataGrid = new DataGridViewRow();
                            GrdReqItem.Rows.Insert(GrdReqItem.CurrentRow.Index, DataGrid);
                        }
                    }
                    SW.SWRowHeaderNo(GrdReqItem);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void GrdReqItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdReqItem);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string PartNo, JobCardNo, MatCode;
            Double qty = 0, DtQty = 0, Norms = 0, InQty = 0.0, RDtQty = 0.0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GridMatReq.RowCount; i++)
                {
                    JobCardNo = Convert.ToString(GridMatReq.Rows[i].Cells[0].Value);
                    PartNo = Convert.ToString(GridMatReq.Rows[i].Cells[3].Value).Trim();
                    qty = Convert.ToDouble(GridMatReq.Rows[i].Cells[6].Value);
                    string sp = PartNo;
                    string[] sps;
                    sps = sp.Split("-".ToCharArray());

                    StrFlag = true;

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    //int intr = 0;
                    //intr = 0;
                    if (Convert.ToString(GridMatReq.Rows[i].Cells[8].Value) == "BOM")
                    {
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData1.Rows[inti]["ItemCode"].ToString().Trim() == PartNo))
                            {
                                InQty = Convert.ToDouble(DtData1.Rows[inti]["ReqQty"].ToString());
                                MatCode = Convert.ToString(DtData1.Rows[inti]["InnerItemCode"].ToString());
                                Norms = 1; 
                               // Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwBom", "ItemCode", sps[0], "MatCode", MatCode, "", ""));
                                DtQty = Math.Round(InQty / Norms);
                            }
                        }
                    }
                    else
                    {
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData1.Rows[inti]["ItemCode"].ToString().Trim() == PartNo))
                            {
                                InQty = Convert.ToDouble(DtData1.Rows[inti]["ReqQty"].ToString());
                                MatCode = Convert.ToString(DtData1.Rows[inti]["InnerItemCode"].ToString());
                                //Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "Tbl_BomDt", "ItemCode", PartNo, "MatCode", MatCode, "", ""));
                                DtQty = InQty;

                            }
                        }
                    }
                    RDtQty = Math.Round(DtQty, 0);
                    if (qty != RDtQty)
                    {
                        MessageBox.Show("Part Quantity and Inner Material Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                        StrFlag = false;
                        goto End;
                    }
                    DtQty = 0;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;

        }

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobCardDate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtJobCardDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtPartName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmMatReq_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Production", "Material Request");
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

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[2].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 0)
                    {
                        SW.SetFunctionalrights("Production", "Material Request");
                        //FrmMatReq_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = (Convert.ToString(GrdType.CurrentRow.Cells[5].Value));
                        TxtLocationName.Text = (Convert.ToString(GrdType.CurrentRow.Cells[6].Value));
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtReqNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        txtAccyr.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplayDtTable("SelectOld", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplayInnerTable("SelectInnOld", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));                    
                        tabControl1.SelectedTab = Add;
                        GrdReqItem.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        txtReqBy.Text = MdlAuto.StrUserName;
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {
                        SW.SetFunctionalrights("Production", "Material Request");
                        SW.SWFormButtonStatus(this, "Delete");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Reqution No", "Tbl_MatIssHd", "RequestNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "", "", "Material Issue"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                txtReqBy.Text = MdlAuto.StrUserName;
                                DeleteDtData = BL.MatReqselect("Delete", Convert.ToString(GrdType.CurrentRow.Cells[2].Value),"","","","","","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSReq.Clear();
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

        private void FrmMatReq_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Material Requisition", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Material Requisition", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                    if (SW.ChkReverseData("This Reqution No", "Tbl_MatIssHd", "RequestNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", "Material Issue"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (txtReqNo.Text == "")
                {
                    MessageBox.Show("Requsition No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtReqNo.Focus();
                }
                else
                {
                    if (CmbReqType.Text != "Process Request")
                    {
                        if (SW.SWGridValidate(GridMatReq))
                        {
                            if (CmbReqType.Text == "General Request" || CmbReqType.Text == "WIP Request")
                            {
                                if (ChkInnerQty() == false)
                                {
                                    return;
                                }
                            }
                            if (SW.ValidateForm(this))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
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
                TxtSReq.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSJobInitiation.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSReq.Focus(); 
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
                //GrdType.Rows.Clear();
                DataTable DtFill = new DataTable();
                DtFill = BL.MatReqselect("FillGrid", TxtSReq.Text,TxtSLocCode.Text,TxtSJobInitiation.Text,TxtSItemCode.Text,TxtFrom.Text,TxtTo.Text,"");
                int row = DtFill.Rows.Count;
                if (DtFill.Rows.Count > 0)
                {
                    GrdType.DataSource = DtFill;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DtFill;
                    GrdType.Refresh();
                }
                /*GrdType.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DtFill.Rows[i]["ReqNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DtFill.Rows[i]["ReqDt"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = DtFill.Rows[i]["JobInitiationNo"].ToString();
                    GrdType.Rows[i].Cells[3].Value = DtFill.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[4].Value = DtFill.Rows[i]["LocationName"].ToString();
                    string ItemCode = SW.SWGet_Name("ItemCode", "Tbl_JobInitiationHd", "JobInitiationNo", DtFill.Rows[i]["JobInitiationNo"].ToString());
                    GrdType.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", ItemCode);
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
                //GrdType.Rows.Clear();
                DataTable DtFill = new DataTable();
                DtFill = BL.MatReqselect("ShowAll", MdlAuto.StrAccYear, TxtSLocCode.Text, TxtSJobInitiation.Text, TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "");
                int row = DtFill.Rows.Count;
                if (DtFill.Rows.Count > 0)
                {
                    GrdType.DataSource = DtFill;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DtFill;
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


        private void TxtSReq_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                //DataTable Dt = new DataTable();
                //Dt = BL.MatReqselect("SelectHd", TxtSReq.Text);
                //int row = Dt.Rows.Count;
                //GrdType.Rows.Clear();
                //for (int i = 0; i < row; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = Dt.Rows[i]["ReqNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(Dt.Rows[i]["ReqDt"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = Dt.Rows[i]["JobInitiationNo"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = Dt.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = Dt.Rows[i]["LocationName"].ToString();
                //}
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSReq_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MatReq");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSReq_Enter(object sender, EventArgs e)
        {
            try
            {
                LblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSReq_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MatReq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void TxtSReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MatReq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void TxtSReq_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEdit.Visible = false;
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

        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Material Request");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdReqItem.Rows.Clear();
                    GridMatReq.Rows.Clear();
                    GridMatReq1.Rows.Clear();
                    SW.SWCntrlsClear(this); 
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbReqType.Text = "General Request";
                    GridMatReq.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();                   
                    GrdReqItem.Rows.Clear();
                    GridMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);   
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("Production", "Material Request");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                }

                if (StrAction == "Cancel")
                {
                    DtData1.Rows.Clear();                   
                    GrdReqItem.Rows.Clear();
                    GridMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);      
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbReqType.Text = "General Request";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        private void GridMatReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (CmbReqType.Text == "Shearing Request")
                    {
                        if (GridMatReq.CurrentCell.ColumnIndex == 0)
                        {
                            e.Handled = true;
                            Callsearch("BItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                        }
                    }
                    if (CmbReqType.Text == "Discrete")
                    {
                        if (GridMatReq.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("JobcardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void GrdReqItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdReqItem.CurrentCell.ColumnIndex == 0)
                    {
                        if (CmbReqType.Text == "General Request")
                        {
                            if (Convert.ToString(GridMatReq.CurrentRow.Cells[8].Value) == "Semi Finished")
                            {
                                Callsearch("SFMat");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                                FrmV.Show(this);
                                e.Handled = true;
                            }
                            else
                            {
                                Callsearch("Material");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                                FrmV.Show(this);
                                e.Handled = true;
                            }
                        }
                        else
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                            e.Handled = true;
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                    FrmV.Show(this);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label6, LblHp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
                        CodeGen();
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                    FrmV.Show(this);
                    e.Handled = true;
                    CodeGen();
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobInitNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbReqType.Text == "Process Request")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("JobCardProcess");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
                        CodeGen();
                    }
                }
                else
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("JobInitiation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtJobInitNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbReqType.Text == "Process Request")
                        {
                            Callsearch("JobCardProcess");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                            CodeGen();
                        }
                        else
                        {
                            Callsearch("JobInitiation");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                            FrmV.Show(this);
                            CodeGen();
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobInitNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbReqType.Text == "Process Request")
                    {
                        Callsearch("JobCardProcess");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
                        CodeGen();
                    }
                    else
                    {
                        Callsearch("JobInitiation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                        FrmV.Show(this);
                        CodeGen();
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobInitNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label15,LblHp,0);
        }

        private void TxtJobInitNo_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }
        private void JobInitFillGrid(String InitiationNo,String ItemCode)
        {
            try
            {
                string LocType = "";
                GridMatReq.Rows.Clear();
                DataTable DTSubAssembly = new DataTable();
                DTSubAssembly = BL.MatReqselect("FillJobInitiation", InitiationNo, ItemCode, "", "", "", "", "");
                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                {
                   
                    GridMatReq.Rows.Add();
                    GridMatReq.Rows[i].Cells[0].Value = DTSubAssembly.Rows[i]["JobCardNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                    GridMatReq.Rows[i].Cells[1].Value = Convert.ToDateTime(DTSubAssembly.Rows[i]["JobCardDate"]).ToString("dd/MM/yyyy");
                    GridMatReq.Rows[i].Cells[3].Value = DTSubAssembly.Rows[i]["ItemCode"].ToString();
                    GridMatReq.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DTSubAssembly.Rows[i]["ItemCode"].ToString());
                    GridMatReq.Rows[i].Cells[5].Value = DTSubAssembly.Rows[i]["ItemName"].ToString();
                    GridMatReq.Rows[i].Cells[6].Value = DTSubAssembly.Rows[i]["JobCardQty"].ToString();
                    GridMatReq.Rows[i].Cells[7].Value = DTSubAssembly.Rows[i]["UOM"].ToString();
                    if (txtRemarks.Text=="")
                    {
                          txtRemarks.Text  = SW.SWGet_Name("Remarks","Tbl_JobCard","JobCardNo",DTSubAssembly.Rows[i]["JobCardNo"].ToString());
                    }
                  //  GridMatReq.Rows[i].Cells[10].Value = SW.SWGet_Name("Remarks","Tbl_JobCard","JobCardNo",DTSubAssembly.Rows[i]["JobCardNo"].ToString());
                  ///  LocType = SW.SWGet_Name("LocationType", "ViwJobCard", "SubAssJobCardNo", DTSubAssembly.Rows[i]["JobCardNo"].ToString());

                    LocType = SW.SWGet_NameTwo("Location", "Tbl_FlowProcessDt", "ItemCode", DTSubAssembly.Rows[i]["ItemCode"].ToString(),"OpNo","10");

                    
                    if (LocType.ToUpper() == "INHOUSE")
                    {
                        GridMatReq.Rows[i].Cells[9].Value = "InHouse";
                    }
                    else if (LocType.ToUpper() == "SUBCONTRACTOR")
                    {
                        GridMatReq.Rows[i].Cells[9].Value = "SubContractor";
                    }
                    else
                    {
                        GridMatReq.Rows[i].Cells[9].Value = "Both";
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

        private void TxtJobIniDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblJobDt, lbldate, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtJobIniDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
               
               // int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtJobIniDate);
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

        private void TxtJobIniDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtJobIniDate.Text.Length < 10)
                {
                    SW.IsDate(txtDt.Text);
                    TxtJobIniDate.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }





        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


            for (int i = 0; i < GridMatReq.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                String Location = TxtJobInitNo.Text.Substring(0, 5);
               // DRow1["ItemCode"] = Convert.ToString(TxtLocationCode.Text+""+ GridMatReq.Rows[i].Cells[0].Value);
                DRow1["ItemCode"] = Convert.ToString(Location + "" + GridMatReq.Rows[i].Cells[0].Value);
                DRow1["ReceivedQty"] = "0.0";
                DTMain.Rows.Add(DRow1);
            }


            DataTable DT = new DataTable();
            DT = BL.MatReqselectPending("InnerChk", "", "", "", TxtLocationCode.Text, DTMain,DtData1,"","");

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                }
            }
            DTMain.Rows.Clear();
            return ChkQty;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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
                SW.VisibleF1Hlp(TxtSLocName, LblEdit, 0);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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
            LblEdit.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSJobInitiation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SJobInitiation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                FrmV.ShowDialog(this);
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
                SW.VisibleF1Hlp(TxtSJobInitiation, LblEdit, 0);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SJobInitiation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void TxtSJobInitiation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SJobInitiation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void TxtSJobInitiation_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSJobInitiation_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SItem");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
                FrmV.ShowDialog(this);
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
                SW.VisibleF1Hlp(TxtSItemName, LblEdit, 0);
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReq");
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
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
            FillGrid();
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
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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
            FillGrid();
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
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void CmbReqType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbReqType.Text == "Shearing Request")
            {
                label7.Visible = false;
                label14.Visible = false;
                label11.Visible = false;
                TxtJobInitNo.Visible = false;
                label15.Visible = false;
                label13.Visible = false;
                TxtJobIniDate.Visible = false;
                dateTimePicker1.Visible = false;
                LblJobDt.Visible = false;
                GridMatReq.Columns[0].Visible = false;
                GridMatReq.Columns[1].Visible = false;
                GridMatReq.Columns[6].HeaderText = "Quantity";
                GridMatReq1.Visible = false;
                GridMatReq.Visible = true;
            }
            if (CmbReqType.Text == "Discrete")
            {
                label7.Visible = false;
                label14.Visible = false;
                label11.Visible = false;
                TxtJobInitNo.Visible = false;
                label15.Visible = false;
                label13.Visible = false;
                TxtJobIniDate.Visible = false;
                dateTimePicker1.Visible = false;
                GridMatReq.Columns[0].Visible = true;
                GridMatReq.Columns[1].Visible = true;
                GridMatReq.Columns[6].HeaderText = "JobCard Qty";
                GridMatReq1.Visible = false;
                GridMatReq.Visible = true;
            }
            else if (CmbReqType.Text == "Process Request")
            {
                label7.Visible = true;
                label14.Visible = true;
                label11.Visible = false;
                TxtJobInitNo.Visible = true;
                label15.Visible = true;
                label13.Visible = false;
                TxtJobIniDate.Visible = true;
                dateTimePicker1.Visible = true;
                LblJobDt.Visible = true;
                GridMatReq1.Columns[6].HeaderText = "JobCard Qty";
                GridMatReq1.Visible = true;
                GridMatReq.Visible = false;
            }
            else
            {
                label7.Visible = false;
                label14.Visible = false;
                label11.Visible = true;
                TxtJobInitNo.Visible = true;
                label15.Visible = true;
                label13.Visible = true;
                TxtJobIniDate.Visible = true;
                dateTimePicker1.Visible = true;
                LblJobDt.Visible = true;
                GridMatReq.Columns[0].Visible = true;
                GridMatReq.Columns[1].Visible = true;
                GridMatReq.Columns[6].HeaderText = "Quantity";
                GridMatReq1.Visible = false;
                GridMatReq.Visible = true;
            }
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtJobInitNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void GridMatReq_Leave(object sender, EventArgs e)
        {
            
        }

        private void GridMatReq_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {

        }
        private void JobInitFillGrid1(String InitiationNo)
        {
            try
            {
                string LocType = "";
                GridMatReq1.Rows.Clear();
                DataTable DTSubAssembly = new DataTable();
                DTSubAssembly = BL.MatReqselect("FillJobInitiation1", InitiationNo, "", "", "", "", "", "");
                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                {

                    GridMatReq1.Rows.Add();
                    GridMatReq1.Rows[i].Cells[3].Value = DTSubAssembly.Rows[i]["ItemCode"].ToString();
                    GridMatReq1.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DTSubAssembly.Rows[i]["ItemCode"].ToString());
                    GridMatReq1.Rows[i].Cells[5].Value = DTSubAssembly.Rows[i]["ItemName"].ToString();
                    GridMatReq1.Rows[i].Cells[6].Value = DTSubAssembly.Rows[i]["Qty"].ToString();
                    GridMatReq1.Rows[i].Cells[7].Value = DTSubAssembly.Rows[i]["UOM"].ToString();
                    GridMatReq1.Rows[i].Cells[8].Value = DTSubAssembly.Rows[i]["ProductionQty"].ToString();
                    GridMatReq1.Rows[i].Cells[9].Value = "NOS";
                    GridMatReq1.Rows[i].Cells[11].Value = "InHouse";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridMatReq1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridMatReq1.CurrentCell.ColumnIndex == 12)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        MainVisibleStatus("Disable");
                            LblJobCardNo.Visible = false;
                            TxtJobCardNo.Visible = false;
                            LblJobCardDate.Visible = false;
                            TxtJobCardDate.Visible = false;
                            TxtItemCode.Text = (Convert.ToString(GridMatReq1.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq1.CurrentRow.Cells[5].Value));
                            String Location = TxtJobInitNo.Text.Substring(0, 5);

                            DataTable DT = new DataTable();
                            DT = BL.MatReqselectPending("FillJobInitiationItem1",TxtJobInitNo.Text,
                                Location + "" + TxtJobCardNo.Text, Convert.ToString(GridMatReq1.CurrentRow.Cells[3].Value), TxtLocationCode.Text, DtAllocate1, DtData1,
                                Convert.ToString(GridMatReq1.CurrentRow.Cells[6].Value), Convert.ToString(GridMatReq1.CurrentRow.Cells[3].Value));
                            if (DT.Rows.Count > 0)
                            {
                                GrdReqItem.Rows.Clear();
                                for (int i = 0; i < DT.Rows.Count; i++)
                                {
                                    GrdReqItem.Rows.Add();
                                    GrdReqItem.Rows[i].Cells[0].Value = DT.Rows[i]["GroupCode"].ToString();
                                    GrdReqItem.Rows[i].Cells[1].Value = DT.Rows[i]["GroupName"].ToString();
                                    GrdReqItem.Rows[i].Cells[2].Value = DT.Rows[i]["GrdItemCode"].ToString();
                                    GrdReqItem.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["GrdItemCode"].ToString());
                                    GrdReqItem.Rows[i].Cells[4].Value = DT.Rows[i]["GrdItemName"].ToString();
                                    GrdReqItem.Rows[i].Cells[5].Value = DT.Rows[i]["Qty"].ToString();
                                    GrdReqItem.Rows[i].Cells[6].Value = DT.Rows[i]["UOM"].ToString();
                                    //new
                                    // GrdReqItem.Rows[i].Cells[9].Value = SW.SWGet_Name("MaterialType", "Tbl_JobInitiationDt", "JobInitiationNo",   TxtLocationCode.Text + TxtJobInitNo.Text);
                                    GrdReqItem.Rows[i].Cells[9].Value = SW.SWGet_Name("MaterialType", "Tbl_JobInitiationDt", "JobInitiationNo", TxtJobInitNo.Text);
                                   
                                    //end
                                }
                                //TEST
                                DisplayStockQty1();
                                //Double Qty = 0.00;
                                //Qty = Convert.ToDouble(GridMatReq1.CurrentRow.Cells[6].Value);
                            }
                    }
                    else if (BtnSubmit.Text == "&Update")
                    {
                            MainVisibleStatus("Disable");
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGridNew(DtData1, "DtData1");
                            }
                            int Count = GridMatReq1.RowCount;
                            LblJobCardNo.Visible = false;
                            TxtJobCardNo.Visible = false;
                            LblJobCardDate.Visible = false;
                            TxtJobCardDate.Visible = false;
                            TxtItemCode.Text = (Convert.ToString(GridMatReq1.CurrentRow.Cells[3].Value));
                            TxtItemName.Text = (Convert.ToString(GridMatReq1.CurrentRow.Cells[5].Value));
                            MainVisibleStatus("Disable");
                        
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

        private void DisplayStockQty1()
        {
            try
            {
                String JobCardNo, ItemCode, GroupCode, MatCode;
                //String CustCode, StrSql, WOType;
                Double StkQty;
                StkQty = 0;
                for (int i = 0; i < GrdReqItem.RowCount; i++)
                {
                    JobCardNo = TxtJobInitNo.Text;
                    ItemCode = Convert.ToString(GridMatReq1.CurrentRow.Cells[3].Value);
                    GroupCode = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
                    MatCode = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);

                    DataTable DtStk = new DataTable();
                    StkQty = 0;
                    string JobCardType = SW.SWGet_Name("category", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value));
                    if (JobCardType == "Raw Material")
                    {
                        DtStk = BL.MatReqselect("MainStockProcess", "", TxtLocationCode.Text, "", MatCode, "", JobCardType, "");
                    }
                    else if (JobCardType == "Sub Assembly")
                    {
                        DtStk = BL.MatReqselect("MainStockProcess", "", TxtLocationCode.Text, "", MatCode, "", JobCardType, "");
                    }
                    if (DtStk.Rows.Count > 0)
                    {
                        if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                        }
                    }
                    GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();


                    //DtStk.Rows.Clear();
                    //StkQty = 0;
                    //DtStk = BL.MatReqselect("ReserveStock", MatCode, TxtLocationCode.Text, "", MatCode, "", "", "");
                    //if (DtStk.Rows.Count > 0)
                    //{
                    //    if (DtStk.Rows[0]["Qty"] == DBNull.Value)
                    //    {
                    //        StkQty = 0;
                    //    }
                    //    else
                    //    {
                    //        StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
                    //    }
                    //}
                    //GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();


                    #region Old Code

                    //}
                    //else
                    //{
                    //    WOType = SW.SWGet_Name("WoType", "Tbl_JobCard", "JobCardNo", JobCardNo);
                    //    if (WOType == "Service Order")
                    //    {
                    //        con = SW.SwotConnection();
                    //        DataSet ds = new DataSet();
                    //        CustCode = SW.SWGet_Name("CustomerCode", "Tbl_JobCard", "JobCardNo", JobCardNo);
                    //        StrSql = "Select Sum(Qty) Qty from Tbl_CustMatStock where CustCode='" + CustCode + "' and InnerItemCode='" + MatCode + "' and round(Qty,0)>=1";
                    //        SDA = new SqlDataAdapter(StrSql, con);
                    //        SDA.Fill(ds, "Tbl_CustMatStock");
                    //        int row = ds.Tables[0].Rows.Count;
                    //        for (int j = 0; j < row; j++)
                    //        {
                    //            if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
                    //            {
                    //                StkQty = 0;
                    //            }
                    //            else
                    //            {
                    //                StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
                    //            }
                    //        }
                    //    }
                    //    else if (WOType == "Sale Order" || WOType == "Work Order")
                    //    {
                    //        con = SW.SwotConnection();
                    //        DataSet ds = new DataSet();
                    //        StrSql = "Select Sum(Quantity) Qty from Tbl_GrnMatStock where  InnerItemCode='" + MatCode + "' and round(Quantity,0)>=1";
                    //        SDA = new SqlDataAdapter(StrSql, con);
                    //        SDA.Fill(ds, "Tbl_GrnMatStock");
                    //        int row = ds.Tables[0].Rows.Count;
                    //        for (int j = 0; j < row; j++)
                    //        {
                    //            if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
                    //            {
                    //                StkQty = 0;
                    //            }
                    //            else
                    //            {
                    //                StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
                    //            }
                    //        }
                    //    }
                    //    GrdReqItem.Rows[i].Cells[6].Value = StkQty.ToString();
                    //}

                    #endregion

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Cross
        //private void DisplayStockQty()
        //{
        //    try
        //    {
        //        String JobCardNo, ItemCode, GroupCode, MatCode;
        //        //String CustCode, StrSql, WOType;
        //        Double StkQty;
        //        StkQty = 0;
        //        for (int i = 0; i < GrdReqItem.RowCount; i++)
        //        {
        //            JobCardNo = Convert.ToString(GridMatReq.CurrentRow.Cells[0].Value);
        //            ItemCode = Convert.ToString(GridMatReq.CurrentRow.Cells[3].Value);
        //            GroupCode = Convert.ToString(GrdReqItem.Rows[i].Cells[0].Value);
        //            MatCode = Convert.ToString(GrdReqItem.Rows[i].Cells[2].Value);


        //            DataTable DtStk = new DataTable();
        //            StkQty = 0;

        //            string JobCardType = SW.SWGet_Name("JobCardType", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + JobCardNo);
        //            string custcode = SW.SWGet_Name("custcode", "Tbl_JobCard", "JobCardNo", TxtLocationCode.Text + JobCardNo);
        //            string MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", TxtLocationCode.Text + JobCardNo, "ItemCode", MatCode);
        //            if (MaterialType == "")
        //            {
        //                String EqualItemCode = SW.SWGet_Name("EqualItemCode", "Tbl_JobInitiationDt", "SubAssJobCardNo", TxtLocationCode.Text + JobCardNo);
        //                if (EqualItemCode != "")
        //                {
        //                    MaterialType = SW.SWGet_NameTwo("MaterialType", "Tbl_JobInitiationDt", "SubAssJobCardNo", TxtLocationCode.Text + JobCardNo, "EqualItemCode", MatCode);
        //                }
        //            }

        //            if (JobCardType == "Labour")
        //            {
        //                DtStk = BL.MatReqselect("MainStock", "", TxtLocationCode.Text, "", MatCode, MaterialType, "Labour", custcode);
        //            }
        //            else
        //            {
        //                DtStk = BL.MatReqselect("MainStock", "", TxtLocationCode.Text, "", MatCode, MaterialType, "", "");
        //            }
        //            if (DtStk.Rows.Count > 0)
        //            {
        //                if (DtStk.Rows[0]["Qty"] == DBNull.Value)
        //                {
        //                    StkQty = 0;
        //                }
        //                else
        //                {
        //                    StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
        //                }
        //            }
        //           // GrdReqItem.Rows[i].Cells[6].Value = StkQty.ToString();
        //            GrdReqItem.Rows[i].Cells[7].Value = StkQty.ToString();



        //            DtStk.Rows.Clear();
        //            StkQty = 0;
        //            DtStk = BL.MatReqselect("ReserveStock", MatCode, TxtLocationCode.Text, "", MatCode, "", "", "");
        //            if (DtStk.Rows.Count > 0)
        //            {
        //                if (DtStk.Rows[0]["Qty"] == DBNull.Value)
        //                {
        //                    StkQty = 0;
        //                }
        //                else
        //                {
        //                    StkQty = Convert.ToDouble(DtStk.Rows[0]["Qty"].ToString());
        //                }
        //            }
        //            GrdReqItem.Rows[i].Cells[8].Value = StkQty.ToString();


        //            #region Old Code

        //            //}
        //            //else
        //            //{
        //            //    WOType = SW.SWGet_Name("WoType", "Tbl_JobCard", "JobCardNo", JobCardNo);
        //            //    if (WOType == "Service Order")
        //            //    {
        //            //        con = SW.SwotConnection();
        //            //        DataSet ds = new DataSet();
        //            //        CustCode = SW.SWGet_Name("CustomerCode", "Tbl_JobCard", "JobCardNo", JobCardNo);
        //            //        StrSql = "Select Sum(Qty) Qty from Tbl_CustMatStock where CustCode='" + CustCode + "' and InnerItemCode='" + MatCode + "' and round(Qty,0)>=1";
        //            //        SDA = new SqlDataAdapter(StrSql, con);
        //            //        SDA.Fill(ds, "Tbl_CustMatStock");
        //            //        int row = ds.Tables[0].Rows.Count;
        //            //        for (int j = 0; j < row; j++)
        //            //        {
        //            //            if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
        //            //            {
        //            //                StkQty = 0;
        //            //            }
        //            //            else
        //            //            {
        //            //                StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
        //            //            }
        //            //        }
        //            //    }
        //            //    else if (WOType == "Sale Order" || WOType == "Work Order")
        //            //    {
        //            //        con = SW.SwotConnection();
        //            //        DataSet ds = new DataSet();
        //            //        StrSql = "Select Sum(Quantity) Qty from Tbl_GrnMatStock where  InnerItemCode='" + MatCode + "' and round(Quantity,0)>=1";
        //            //        SDA = new SqlDataAdapter(StrSql, con);
        //            //        SDA.Fill(ds, "Tbl_GrnMatStock");
        //            //        int row = ds.Tables[0].Rows.Count;
        //            //        for (int j = 0; j < row; j++)
        //            //        {
        //            //            if (ds.Tables[0].Rows[j]["Qty"] == DBNull.Value)
        //            //            {
        //            //                StkQty = 0;
        //            //            }
        //            //            else
        //            //            {
        //            //                StkQty = Convert.ToDouble(ds.Tables[0].Rows[j]["Qty"].ToString());
        //            //            }
        //            //        }
        //            //    }
        //            //    GrdReqItem.Rows[i].Cells[6].Value = StkQty.ToString();
        //            //}

        //            #endregion

        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

    }
}
