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

namespace SWOT_MFG
{
    public partial class FrmMatReturnInspection : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();        
        Blayer BL = new Blayer();             
        int _intIncNo;
        String StrAction, ErrorResult;

        DataTable DtData1;
        DataTable DtAllocate1 ;
        DataRow DRow1;

        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3= new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();

        DataRow DRow2;
        DataRow DRow3;
        DataRow DRow4;
        DataRow DRow5;
        int Flag = 0;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;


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

        public FrmMatReturnInspection()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtReturnNo1.ForeColor = Color.Gray;
            txtReturnNo1.Text = "Press F1 For Help";
            this.txtReturnNo1.Leave += new System.EventHandler(this.txtReturnNo1_Leave);
            this.txtReturnNo1.Enter += new System.EventHandler(this.txtReturnNo1_Enter);
            txtJobcardNo1.ForeColor = Color.Gray;
            txtJobcardNo1.Text = "Press F1 For Help";
            this.txtJobcardNo1.Leave += new System.EventHandler(this.txtJobcardNo1_Leave);
            this.txtJobcardNo1.Enter += new System.EventHandler(this.txtJobcardNo1_Enter);

            TxtSMRN.Text = "Press F1 For Help";
            this.TxtSMRN.Leave += new System.EventHandler(this.TxtSMRN_Leave);
            this.TxtSMRN.Enter += new System.EventHandler(this.TxtSMRN_Enter);
            txtLocationCode1.ForeColor = Color.Gray;
            txtLocationCode1.Text = "Press F1 For Help";
            this.txtLocationCode1.Leave += new System.EventHandler(this.txtLocationCode1_Leave);
            this.txtLocationCode1.Enter += new System.EventHandler(this.txtLocationCode1_Enter);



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
                        _intIncNo = SW.SWGetMaxCode("Tbl_MatReturnInspHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                        TxtRetNo.Text ="MRI" +  Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtRetDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtInspectedBy.Text = MdlAuto.StrUserName;
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtRetDt.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtRetDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }

                        DtData1.Rows.Clear();  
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
                        _intIncNo = SW.SWGetMaxCode("Tbl_MatReturnInspHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                        TxtRetNo.Text ="MRI" + Convert.ToString(string.Format("{0:D5}", _intIncNo));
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

                if (TxtLocationCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                }

                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdMatReturn);
                SW.SWRowHeaderNo(GrdMatReturn);
                SW1.DatePickerValidation(Dtp1);
                StrAction = "Save";
                SW.SetFunctionalrights("Quality", "Material Return Inspection");
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode .Focus();
               // FillGrid1();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                SW.AccyearValidation(TxtFrom, TxtTo, Dtp5, Dtp6);
                DtData.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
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
                DtData.Columns.Add(new DataColumn("AcceptQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("RejectQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReworkQty", typeof(string)));
                DtData.Columns.Add(new DataColumn("ReturnParty", typeof(string)));
                DtData.Columns.Add(new DataColumn("Scrap", typeof(string)));
               



                DtData1 = new DataTable();
                DtData1.Columns.Add("InspectionNo", typeof(String));
                DtData1.Columns.Add("JobCardNo", typeof(String));
                DtData1.Columns.Add("ItemCode", typeof(String));
                DtData1.Columns.Add("SupplierCode", typeof(String));
                DtData1.Columns.Add("ReturnQty", typeof(String));
                DtData1.Columns.Add("SlNo", typeof(int));



                DtData2.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));


                DtData3.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtData4.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
                DtData4.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));


                DtData5 = new DataTable();
                DtData5.Columns.Add("InspectionNo", typeof(String));
                DtData5.Columns.Add("JobCardNo", typeof(String));
                DtData5.Columns.Add("ItemCode", typeof(String));
                DtData5.Columns.Add("SubcontractorCode", typeof(String));
                DtData5.Columns.Add("ReworkQty", typeof(String));
                DtData5.Columns.Add("SlNo", typeof(int));
                TxtInspectedBy.Text = MdlAuto.StrUserName;
                // FillGrid();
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
                if (StrAction == "Save")
                {
                    CodeGenNew();
                }
                DataTable DtInsert = new DataTable();
                string com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;

                DataRow DRow = null;

                
                for (int i = 0; i < GrdMatReturn.RowCount - 1; i++)
                {

                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) > 0)
                    {

                        DRow = DtData.NewRow();
                        DRow["InspectionNo"] = com.ToString();
                        DRow["JobCardNo"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value);
                        DRow["ProductCode"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[1].Value);
                        DRow["ProductName"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[2].Value);
                        DRow["GroupName"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[3].Value);
                        DRow["ItemCode"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        DRow["ItemName"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[5].Value);
                        DRow["IssueQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[6].Value);
                        DRow["ReturnQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[7].Value);
                        DRow["UOM"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[8].Value);
                        DRow["ReturnType"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[9].Value);
                        DRow["AcceptQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[10].Value);
                        DRow["RejectQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[11].Value);
                        DRow["ReworkQty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[13].Value);
                        DRow["ReturnParty"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[15].Value);
                        DRow["Scrap"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[17].Value);
                        DRow["Reason"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[18].Value);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        if (CmbType.Text == "General Inspection" && Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) >0 )
                        {
                            if (BtnSubmit.Text == "&Submit")
                            {
                                DataTable DTRW=new DataTable();
                                int RWNo = 0;
                                DTRW = BL.SelectMatReturnInspection("", "RWCodeGen", TxtLocationCode.Text, "", "", "", "", MdlAuto.StrAccYear, "", "");
                                if (DTRW.Rows.Count > 0)
                                {
                                    RWNo = Convert.ToInt16(DTRW.Rows[0]["RWNo"]);
                                }
                                DRow["JobCardNo"] = Convert.ToString(TxtLocationCode.Text + "" + "PSRW" + Convert.ToString(string.Format("{0:D5}", RWNo)) + "/" + TxtAccYear.Text);
                            }
                        }
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }

                }

                DtAllocate1 = DtData1;
                DtAllocate2 = DtData2;
                DtAllocate3 = DtData3;
                DtAllocate4 = DtData4;
                DtAllocate5 = DtData5;
                DtInsert = BL.MatReturnInspection(com.ToString(), TxtRetDt.Text,TxtIssueNo.Text, TxtIssueDt.Text,_intIncNo.ToString(), TxtAccYear.Text,TxtInspectedBy.Text,
                TxtAppBy.Text,TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
                Type, DtAllocate, TxtLocationCode.Text, txtMatIssueNo.Text, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, CmbType.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Inspection No" + " " + _intIncNo + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    GrdMatReturn.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    CmbType.Enabled = true;
                    CmbType.Text = "Material Inspection"; 
                    TxtLocationCode.Focus();
                   
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtData5.Rows.Clear();
                    GrdSubRework.Rows.Clear();
                    GrdReturnToParty.Rows.Clear();
                    GrdRework.Rows.Clear();
                    GrdScrap.Rows.Clear();
                    GrdParty.Rows.Clear();

                   // FillGrid();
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
                  
                    case "MatReturn":
                        if (TxtLocationCode.Text != "")
                        {
                            if (CmbType.Text == "General Inspection")
                            {
                                //SW.SWComSearch("Select distinct a.IssueNo,a.IssueDate,a.RequestNo,a.ItemCode,a.ItemName,a.ReturnQty from  ViwGenMatRetInspPnd  a,Tbl_GenMatReqHd b where a.RequestNo=b.RequestNo and b.ReqType='Quality' and  a.LocationCode ='" + TxtLocationCode.Text + "'", "MatReturn", "a.IssueNo", "a.IssueDate", this, "Where", "Issue No", "Issue Date", "Desc", "a.RequestNo", "Request No", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReturnQty", "Pending Qty", "", "", "", 0, "");
                                SW.SWComSearch("Select distinct a.IssueNo,a.IssueDate,a.RequestNo,a.ItemCode,a.ItemName,a.ReturnQty from  ViwGenMatRetInspPnd  a,Tbl_GenMatReqHd b where a.RequestNo=b.RequestNo and b.ReqType='Quality' and  a.LocationCode ='" + TxtLocationCode.Text + "' and a.IssueDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) ", "MatReturn", "a.IssueNo", "a.IssueDate", this, "Where", "Issue No", "Issue Date", "Desc", "a.RequestNo", "Request No", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReturnQty", "Pending Qty", "", "", "", 0, "");
                           
                            }
                            else
                            {
                                //SW.SWComSearch("Select distinct a.ReturnNo,a.ReturnDt,a.IssueNo,a.IssueDt,a.ReturnBy  from   Tbl_MatReturnHd a where   a.LocationCode ='" + TxtLocationCode.Text + "'  and a.ReturnNo not in(select  distinct ReturnNo from Tbl_MatReturnInspHd) ", "MatReturn", "a.ReturnNo", "a.ReturnDt", this, "Where", "Return No", "Return Date", "Desc", "a.IssueNo", "Issue No", "a.IssueDt", "Issue Date", "a.ReturnBy", "Return By", "", "", "", "", "", 0, "");
                                //SW.SWComSearch("Select distinct a.ReturnNo,a.ReturnDt,a.IssueNo,a.ProductCode,a.ItemCode,a.ItemName,a.ReturnQty from  ViwMatRetInspPnd  a ,Tbl_MatIssHd b  where a.Issueno=b.Issueno and  a.LocationCode ='" + TxtLocationCode.Text + "'", "MatReturn", "a.ReturnNo", "a.ReturnDt", this, "Where", "Return No", "Return Date", "Desc", "a.IssueNo", "Issue No", "b.IssueDate", "Issue Date", "b.RequestNo", "Request No","a.ProductCode", "Product Code", "a.ProductName", "Product Name", "", 0, "");
                                //SW.SWComSearch("Select distinct a.ReturnNo,a.ReturnDt,a.IssueNo,a.ProductCode,a.ItemCode,a.ItemName,a.ReturnQty from  ViwMatRetInspPnd  a ,Tbl_MatIssHd b  where a.Issueno=b.Issueno and  a.LocationCode ='" + TxtLocationCode.Text + "'", "MatReturn", "a.ReturnNo", "a.ReturnDt", this, "Where", "Return No", "Return Date", "Desc", "a.IssueNo", "Issue No", "a.ProductCode", "Product Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReturnQty", "Pending Qty", "", 0, "");
                                SW.SWComSearch("Select distinct a.ReturnNo,a.ReturnDt,a.IssueNo,a.ProductCode,a.ItemCode,a.ItemName,a.ReturnQty from  ViwMatRetInspPnd  a ,Tbl_MatIssHd b  where a.Issueno=b.Issueno and  a.LocationCode ='" + TxtLocationCode.Text + "' and a.ReturnDt<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) ", "MatReturn", "a.ReturnNo", "a.ReturnDt", this, "Where", "Return No", "Return Date", "Desc", "a.IssueNo", "Issue No", "a.ProductCode", "Product Code", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "a.ReturnQty", "Pending Qty", "", 0, "");
                          
                            }
                        }
                        break;
                    case "InspectedBy":
                        if (TxtLocationCode.Text != "")
                        {
                            SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "InspectdBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ApprovedBy":
                        if (TxtLocationCode.Text != "")
                        {
                            SW.SWComSearch("select distinct EmployeeCode,EmployeeName  from Tbl_EmployeeMaster", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    
                    case "Location":
                        //SW.SWComSearch("Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "Supplier":
                        if (CmbType.Text == "General Inspection")
                        {
                            SW.SWComSearch("select PartyCode,PartyName  from Tbl_VendorHd  where PartyType in('Both','Supplier') and PartyName<>''", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            // SW.SWComSearch("select PartyCode,PartyName  from Tbl_VendorHd  where PartyType in('Both','Supplier','SubContractor') and PartyName<>'' and  PartyCode in (select distinct VendorCode  from Tbl_StoreInwardDt where ItemCode='" + txtItemCode.Text + "'  union all select SCCode  from Tbl_SCInspHD   where ProdCode='" + txtItemCode.Text + "')", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select PartyCode,PartyName  from Tbl_VendorHd  where PartyType in('Both','Supplier') and PartyName<>'' and  PartyCode in (select SupplierCode  from  GetSupplier('" + txtItemCode.Text + "'))", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "MatRetInspection":
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a, Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and b.JobCardNo='" + txtJobcardNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where  a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }

                        if ((txtLocationCode1.Text != "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and b.JobCardNo='" + txtJobcardNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.InspectionNo,a.InspectionDt,a.ReturnNo,b.JobCardNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "MatRetInspection", "a.InspectionNo", "a.InspectionDt", this, "where", "Inspection No", "Inspection Date", "Desc", "a.ReturnNo", "Return No", "b.JobCardNo", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "JobcardNo1":
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a, Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.InspectionNo='" + TxtSMRN.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtReturnNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.InspectionNo='" + TxtSMRN.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and a.InspectionNo='" + TxtSMRN.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtReturnNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct b.JobCardNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.ReturnNo='" + txtReturnNo1.Text + "' and a.InspectionNo='" + TxtSMRN.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "JobcardNo1", "b.JobCardNo", "a.InspectionNo", this, "where", "JobCard No", "Inspection No", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;



                    case "ReturnNo1":
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a, Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.InspectionNo='" + TxtSMRN.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and b.JobCardNo='" + txtJobcardNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "' and  a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and a.InspectionNo='" + TxtSMRN.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text == "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.InspectionNo='" + TxtSMRN.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtLocationCode1.Text != "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.ReturnNo,a.InspectionNo from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b where a.InspectionNo=b.InspectionNo and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.InspectionNo='" + TxtSMRN.Text + "' and a.LocationCode='" + txtLocationCode1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "' and  a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "ReturnNo1", "a.ReturnNo", "a.InspectionNo", this, "where", "Return No", "Inspection No", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;


                    case "Location1":
                        if ((txtReturnNo1.Text == "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                       
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a, Tbl_MatReturnInspDt b,Tbl_Location c where a.LocationCode=c.LocationCode and a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          
                        }


                        if ((txtReturnNo1.Text != "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and a.ReturnNo='" + txtReturnNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");

                        }
                        if ((txtReturnNo1.Text == "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and a.InspectionNo='" + TxtSMRN.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtReturnNo1.Text == "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and b.JobCardNo='" + txtJobcardNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Nsme", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }

                        if ((txtReturnNo1.Text != "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text == "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and a.InspectionNo='" + TxtSMRN.Text + "' and a.ReturnNo='" + txtReturnNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "' and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtReturnNo1.Text != "Press F1 For Help") && (TxtSMRN.Text == "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and  b.JobCardNo='" + txtJobcardNo1.Text + "' and a.ReturnNo='" + txtReturnNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location code", "Location Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtReturnNo1.Text == "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.InspectionNo='" + TxtSMRN.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        if ((txtReturnNo1.Text != "Press F1 For Help") && (TxtSMRN.Text != "Press F1 For Help") && (txtJobcardNo1.Text != "Press F1 For Help"))
                        {
                            SW.SWComSearch("select Distinct a.LocationCode,c.LocationName from Tbl_MatReturnInspHd a,Tbl_MatReturnInspDt b,Tbl_Location c where a.InspectionNo=b.InspectionNo and a.LocationCode=c.LocationCode and b.JobCardNo='" + txtJobcardNo1.Text + "' and a.InspectionNo='" + TxtSMRN.Text + "' and a.ReturnNo='" + txtReturnNo1.Text + "' and  a.AccYear='" + MdlAuto.StrAccYear + "'  and a.InspectionDt between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'", "Location1", "a.LocationCode", "c.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "MatInspRW":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "MatInspRW", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "MatInspRP":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "MatInspRP", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "MatInspSC":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "MatInspSC", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Subcontractor":
                        if (CmbType.Text == "General Inspection")
                        {
                            SW.SWComSearch("select PartyCode,PartyName  from Tbl_VendorHd  where PartyType in('SubContractor','Both') and PartyName<>''", "Subcontractor", "PartyCode", "PartyName", this, "where", "Subcontractor Code", "Subcontractor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            // SW.SWComSearch("select PartyCode,PartyName  from Tbl_VendorHd  where PartyType in('Both','Supplier','SubContractor') and PartyName<>'' and  PartyCode in (select distinct VendorCode  from Tbl_StoreInwardDt where ItemCode='" + txtItemCode.Text + "'  union all select SCCode  from Tbl_SCInspHD   where ProdCode='" + txtItemCode.Text + "')", "Supplier", "PartyCode", "PartyName", this, "where", "Supplier Code", "Supplier Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select PartyCode,PartyName  from Tbl_VendorHd  where PartyType in('Both','SubContractor') and PartyName<>'' and  PartyCode in (select SupplierCode  from  GetSupplier('" + TxtSubItemcode.Text + "'))", "Subcontractor", "PartyCode", "PartyName", this, "where", "Subcontractor Code", "Subcontractor Name", "", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "MatRetInspection":
                        TxtSMRN.Text = FrmView.listvar;
                        break;
                  
                    case "Location":
                        SW.SWCntrlsClear(this);

                        if (TxtLocationCode.Text == "")
                        {
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        }
                        GrdMatReturn.Rows.Clear();
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        TxtIssueNo.Focus();
                        break;

                    case "Supplier":
                        int RowCount;
                        if (SW.SWGridCheckReapted(GrdParty, FrmView.listvar, 0))
                        {
                            GrdParty.Rows.Add();
                            RowCount = GrdParty.RowCount;
                            GrdParty.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdParty.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdParty.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdParty.CurrentCell = GrdParty.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Supplier Already Exist", SW.strCompanyName);
                        }
                        break;
                    case  "Subcontractor":

                        
                        if (SW.SWGridCheckReapted(GrdSubRework, FrmView.listvar, 0))
                        {
                            GrdSubRework.Rows.Add();
                            RowCount = GrdSubRework.RowCount;
                            GrdSubRework.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdSubRework.Rows[RowCount- 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdSubRework.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdSubRework.CurrentCell = GrdSubRework.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("This Subcontractor Already Exist", SW.strCompanyName);
                        }
                        break;

                    case "MatReturn":

                        if (CmbType.Text == "General Inspection")
                        {
                            TxtIssueNo.Text = FrmView.listvar;
                            if (Convert.ToString(FrmView.ListSubVar) == "")
                            {
                                TxtIssueDt.Text = "";
                            }
                            else
                            {
                                TxtIssueDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            }

                            txtMatIssueNo.Text = FrmView.ListSubVar1;


                            GrdMatReturn.Rows.Clear();
                            DataTable DT = new DataTable();
                            DT = BL.SelectMatReturnInspection(FrmView.listvar, "FillGenMaterialIssue", "", "", "", "", "", "", "", "");

                            for (int i = 0; i < DT.Rows.Count; i++)
                            {
                                GrdMatReturn.Rows.Add();
                                GrdMatReturn.Rows[i].Cells[4].Value = DT.Rows[i]["ItemCode"].ToString();
                                GrdMatReturn.Rows[i].Cells[5].Value = DT.Rows[i]["ItemName"].ToString();
                                GrdMatReturn.Rows[i].Cells[6].Value = DT.Rows[i]["ReturnQty"].ToString();
                                GrdMatReturn.Rows[i].Cells[7].Value = "0.0";
                                GrdMatReturn.Rows[i].Cells[8].Value = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                                GrdMatReturn.Rows[i].Cells[9].Value = "Defect";
                                GrdMatReturn.Rows[i].Cells[10].Value = "0.0";
                                GrdMatReturn.Rows[i].Cells[15].Value = "0.0";
                                GrdMatReturn.Rows[i].Cells[17].Value = "0.0";
                            }
                            DtData1.Rows.Clear();
                            DtData2.Rows.Clear();
                            DtData3.Rows.Clear();
                            DtData4.Rows.Clear();
                            DtData5.Rows.Clear();
                            GrdSubRework.Rows.Clear();
                            GrdReturnToParty.Rows.Clear();
                            GrdRework.Rows.Clear();
                            GrdScrap.Rows.Clear();
                            GrdParty.Rows.Clear();

                        }
                        else
                        {
                            TxtIssueNo.Text = FrmView.listvar;
                            if (Convert.ToString(FrmView.ListSubVar) == "")
                            {
                                TxtIssueDt.Text = "";
                            }
                            else
                            {
                                TxtIssueDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            }

                            txtMatIssueNo.Text = FrmView.ListSubVar1;


                            GrdMatReturn.Rows.Clear();
                            DataTable DT = new DataTable();
                            DT = BL.SelectMatReturnInspection(FrmView.listvar, "FillMatReturn", "", "", "", "", "", "", "", "");

                            for (int i = 0; i < DT.Rows.Count; i++)
                            {
                                GrdMatReturn.Rows.Add();
                                GrdMatReturn.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                                GrdMatReturn.Rows[i].Cells[1].Value = DT.Rows[i]["ProductCode"].ToString();
                                GrdMatReturn.Rows[i].Cells[2].Value = DT.Rows[i]["ProductName"].ToString();
                                GrdMatReturn.Rows[i].Cells[3].Value = SW.SWGet_Name("SubGroup", "ViwItemDetails", "ItemCode", DT.Rows[i]["ProductCode"].ToString());
                                GrdMatReturn.Rows[i].Cells[4].Value = DT.Rows[i]["ItemCode"].ToString();
                                GrdMatReturn.Rows[i].Cells[5].Value = DT.Rows[i]["ItemName"].ToString();
                                GrdMatReturn.Rows[i].Cells[6].Value = DT.Rows[i]["ReturnQty"].ToString();
                                GrdMatReturn.Rows[i].Cells[7].Value = "0.0";
                                GrdMatReturn.Rows[i].Cells[8].Value = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", DT.Rows[i]["ProductCode"].ToString());
                                GrdMatReturn.Rows[i].Cells[9].Value = "Defect";
                                GrdMatReturn.Rows[i].Cells[10].Value = "0.0";
                                GrdMatReturn.Rows[i].Cells[15].Value = "0.0";
                                GrdMatReturn.Rows[i].Cells[17].Value = "0.0";
                            }
                            DtData1.Rows.Clear();
                            DtData2.Rows.Clear();
                            DtData3.Rows.Clear();
                            DtData4.Rows.Clear();
                            DtData5.Rows.Clear();
                            GrdSubRework.Rows.Clear();
                            GrdReturnToParty.Rows.Clear();
                            GrdRework.Rows.Clear();
                            GrdScrap.Rows.Clear();
                            GrdParty.Rows.Clear();
                        }
                break;

                    case "InspectdBy":
                        TxtInspectedBy .Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;
                    case "ApprovedBy":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        
                        break;
                    case "Location1":
                        txtLocationCode1.Text = FrmView.listvar;
                        txtLocationName1.Text = FrmView.ListSubVar;
                        break;
                    case "ReturnNo1":
                        txtReturnNo1.Text = FrmView.listvar;
                        break;
                    case "JobcardNo1":
                        txtJobcardNo1.Text = FrmView.listvar;
                        break;
                    case "MatInspRW":

                        if (SW.SWGridCheckReaptedTwo(GrdRework, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdRework.Rows.Add();
                            RowCount = GrdRework.RowCount;
                            GrdRework.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdRework.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRework.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRework.CurrentCell = GrdRework.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "MatInspRP":

                        if (SW.SWGridCheckReaptedTwo(GrdReturnToParty, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdReturnToParty.Rows.Add();
                            RowCount = GrdReturnToParty.RowCount;
                            GrdReturnToParty.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdReturnToParty.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdReturnToParty.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdReturnToParty.CurrentCell = GrdReturnToParty.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "MatInspSC":

                        if (SW.SWGridCheckReaptedTwo(GrdScrap, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdScrap.Rows.Add();
                            RowCount = GrdScrap.RowCount;
                            GrdScrap.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdScrap.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdScrap.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdScrap.CurrentCell = GrdScrap.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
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
                DT = BL.SelectMatReturnInspection(ReturnNo, Type, "", "", "", "", "", "", "", "");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i <= DT.Rows.Count - 1; i++)
                    {
                        CmbType.Text = DT.Rows[i]["InspType"].ToString();
                        InspectionType();
                        TxtAccYear.Text = DT.Rows[i]["AccYear"].ToString();
                        
                        if (Convert.ToString(DT.Rows[i]["ReturnDt"]) == "")
                        {
                            TxtIssueDt.Text = "";
                        }
                        else
                        {
                            TxtIssueDt.Text = (Convert.ToDateTime(DT.Rows[i]["ReturnDt"]).ToString("dd/MM/yyyy"));
                        }
                        
                        TxtIssueNo.Text = DT.Rows[i]["ReturnNo"].ToString();

                       // TxtRetNo .Text = DT.Rows[i]["InspectionNo"].ToString();

                        txtMatIssueNo.Text = DT.Rows[i]["IssueNo"].ToString();




                        if (Convert.ToString(DT.Rows[i]["InspectionDt"]) == "")
                        {
                            TxtRetDt.Text = "";
                        }
                        else
                        {
                            TxtRetDt.Text = (Convert.ToDateTime(DT.Rows[i]["InspectionDt"]).ToString("dd/MM/yyyy"));
                        }
                        TxtInspectedBy.Text = DT.Rows[i]["InspectedBy"].ToString();
                        TxtAppBy.Text = DT.Rows[i]["ApprovedBy"].ToString();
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
                dt = BL.SelectMatReturnInspection(ReturnNo, Type, "", "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    GrdMatReturn.Rows.Clear();
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        GrdMatReturn.Rows.Add();
                        GrdMatReturn.Rows[i].Cells[0].Value = dt.Rows[i]["JobCardNo"].ToString();
                        GrdMatReturn.Rows[i].Cells[1].Value = dt.Rows[i]["ProductCode"].ToString();
                        GrdMatReturn.Rows[i].Cells[2].Value = dt.Rows[i]["ProductName"].ToString();
                        GrdMatReturn.Rows[i].Cells[3].Value = dt.Rows[i]["GroupName"].ToString();
                        GrdMatReturn.Rows[i].Cells[4].Value = dt.Rows[i]["ItemCode"].ToString();
                        GrdMatReturn.Rows[i].Cells[5].Value = dt.Rows[i]["ItemName"].ToString();
                        GrdMatReturn.Rows[i].Cells[6].Value = dt.Rows[i]["IssueQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[7].Value = dt.Rows[i]["ReturnQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[8].Value = dt.Rows[i]["UOM"].ToString();
                        GrdMatReturn.Rows[i].Cells[9].Value = dt.Rows[i]["ReturnType"].ToString();

                        GrdMatReturn.Rows[i].Cells[10].Value = dt.Rows[i]["AcceptQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[11].Value = dt.Rows[i]["RejectQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[13].Value = dt.Rows[i]["ReWorkQty"].ToString();
                        GrdMatReturn.Rows[i].Cells[15].Value = dt.Rows[i]["ReturnParty"].ToString();
                        GrdMatReturn.Rows[i].Cells[17].Value = dt.Rows[i]["Scrap"].ToString();
                        GrdMatReturn.Rows[i].Cells[18].Value = dt.Rows[i]["Reason"].ToString();
                        
                        
                        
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
                e.Handled = true;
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
            try
            {

                e.Handled = false;

                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtIssueDt);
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
                            MessageBox.Show("Inspection Date Should be Within the Accounting Year", SW.strCompanyName);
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
                    TxtIssueDt.Focus();
                }
                else if (TxtIssueDt.Text != "")
                {
                    if (SW.EntryDtChkGrt("Issue Date", Convert.ToDateTime(TxtRetDt.Text), Convert.ToDateTime(TxtIssueDt.Text), "Date") == false)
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
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdMatReturn, 0, 13);
                }
                SW.CopyAndPaste(GrdMatReturn, e);
                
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
                        if (SW.ChkRepeatData("Tbl_MatReturnInspHd", "ReturnNo", TxtLocationCode.Text+""+ TxtRetNo.Text + "/" + TxtAccYear.Text) == false)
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
                        Callsearch("MatReturn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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
                    Callsearch("MatReturn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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

        private void txtInspectdBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int KeyDown = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("InspectedBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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

        private void txtInspectdBy_Leave(object sender, EventArgs e)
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

        private void txtInspectdBy_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                   // SW.VisibleF1Hlp(lbls3, lblhelp, 0);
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




        

        private bool ChkQty(string ChkFalg)
        {

            bool RetValue = true;
            Flag = 0;
            for (int i = 0; i < GrdMatReturn.Rows.Count; i++)
            {

                //PndQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[6].Value);
                //ReturnQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value);
                //AccQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value);
                //RejQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value);
                //RWQty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value);
                //RetParty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value);
                //Scrap = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value);

                if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) > 0)
                {

                    Flag = 1;

                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) > Convert.ToDouble(GrdMatReturn.Rows[i].Cells[6].Value))
                    {
                        MessageBox.Show("Inspection Qty Should Not Be Greater Pending Qty");
                        GrdMatReturn.Rows[i].Cells[7].Value = "0.0";
                        RetValue = false;
                    }


                    //if (Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value))) > 0)
                    //{
                    //    GrdMatReturn.Rows[i].Cells[17].Value = Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value)));
                    //}
                    //else
                    //{
                    //    GrdMatReturn.Rows[i].Cells[17].Value = "0.0";
                    //}


                    //if (Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value))) > 0)
                    //{
                    //    GrdMatReturn.Rows[i].Cells[11].Value = Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value)));
                    //}
                    //else
                    //{
                    //    GrdMatReturn.Rows[i].Cells[11].Value = "0.0";
                    //}


                    //if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value)) > 0)
                    //{
                    //    GrdMatReturn.Rows[i].Cells[15].Value = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value));
                    //}
                    //else
                    //{
                    //    GrdMatReturn.Rows[i].Cells[15].Value = "0.0";
                    //}



                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value)))
                    {
                        MessageBox.Show("Inspection Qty Mismatched");
                        GrdMatReturn.Rows[i].Cells[10].Value = "0.0";
                        RetValue = false;
                    }
                    else if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value)))
                    {
                        MessageBox.Show("Rejection Qty Mismatched");
                        GrdMatReturn.Rows[i].Cells[11].Value = "0.0";
                        RetValue = false;
                    }
                    else if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) != (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value)))
                    {
                        MessageBox.Show("Total Rejection Qty Mismatched");
                        RetValue = false;
                    }





                    //EndSt:
                }

            }

            if (Flag == 0 && ChkFalg == "Final")
            {
                MessageBox.Show("Any One Item Inspection Should Be Must");
                RetValue = false;
            }


            return RetValue;
        }








    
        private void GrdMatReturn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (ChkQty("") == false)
                //{
                //    return;
                //}

                //if (ChkQty1("") == false)
                //{
                //    return;
                //} 
                 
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

            
        }

        private bool ChkRejection(string ChkFalg)
        {
        
         bool RetValue1 = true;
            //karthi21042017
           // double value = 0,RemainQty;
            Flag = 0;

            for (int i = 0; i < GrdMatReturn.Rows.Count; i++)
            {
                if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) > 0)
                {


                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) > Convert.ToDouble(GrdMatReturn.Rows[i].Cells[6].Value))
                    {
                        MessageBox.Show("Inspection Qty Should Not Be Greater Pending Qty");
                        GrdMatReturn.Rows[i].Cells[7].Value = "0.0";
                        RetValue1 = false;
                    }
                    if (GrdMatReturn.CurrentCell.ColumnIndex == 13)
                    {
                        if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value)))
                        {
                            MessageBox.Show("Rejection Qty is mismatched");
                            GrdMatReturn.Rows[i].Cells[13].Value = 0.0;
                            RetValue1 = false;
                        }

                    }
                    else if (GrdMatReturn.CurrentCell.ColumnIndex == 15)
                    {
                        if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value)))
                        {
                            MessageBox.Show("Rejection Qty is mismatched");
                            GrdMatReturn.Rows[i].Cells[15].Value = 0.0;
                            RetValue1 = false;
                        }

                    }
                    else if (GrdMatReturn.CurrentCell.ColumnIndex == 17)
                    {
                        if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value)))
                        {
                            MessageBox.Show("Rejection Qty is mismatched");
                            GrdMatReturn.Rows[i].Cells[17].Value = 0.0;
                            RetValue1 = false;
                        }

                    }
                    else if (GrdMatReturn.CurrentCell.ColumnIndex == 10)
                    {
                        if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value)))
                        {
                            MessageBox.Show("Inspection Qty Mismatched");
                            GrdMatReturn.Rows[i].Cells[10].Value = "0.0";
                            RetValue1 = false;
                            //RetValue = false;
                        }
                        if (Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value))) > 0)
                        {
                            GrdMatReturn.Rows[i].Cells[11].Value = Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value)));
                        }


                        else
                        {
                            GrdMatReturn.Rows[i].Cells[11].Value = "0.0";
                        }
                    }
                    else if (GrdMatReturn.CurrentCell.ColumnIndex == 11)
                    {
                        if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) < (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[10].Value) + Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value)))
                        {
                            MessageBox.Show("Inspection Qty Mismatched");
                            GrdMatReturn.Rows[i].Cells[11].Value = "0.0";
                            RetValue1 = false;
                            //RetValue = false;
                        }
                        if (Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value))) > 0)
                        {
                            GrdMatReturn.Rows[i].Cells[10].Value = Convert.ToDouble(Convert.ToDouble(GrdMatReturn.Rows[i].Cells[7].Value) - (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[11].Value)));
                        }


                        else
                        {
                            GrdMatReturn.Rows[i].Cells[10].Value = "0.0";
                        }
                    }


                }
            }
            
            return RetValue1;
                
        }

        private void txtInspectdBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("InspectedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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

        private void txtInspectdBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspectedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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
                    Callsearch("MatReturn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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
                
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "Material Return Inspection");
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
                if (Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 0)
                    {
                        FrmMatReturn_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        SW.SetFunctionalrights("Quality", "Material Return Inspection");
                        SW.SWFormButtonStatus(this, StrAction);

                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells["LocationCode"].Value);
                        TxtLocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells["LocationName"].Value);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value)).Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtRetNo .Text = sps[0];
                        TxtAccYear.Text = sps[1];


                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectDt");
                        DisplaySupplier(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectInner");
                        DisplayRework(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectInnerRW");
                        DisplayReturnToParty(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectInnerRP");
                        DisplayScrap(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectInnerScrap");
                        DisplaySubcontractor(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "SelectInnerSubcontractor");
                        TbCtrlMatRet.SelectedTab = Add;
                        CmbType.Enabled = false;
                        TxtIssueNo.Focus();
                        SW.SetFunctionalrights("Quality", "Material Return Inspection");
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {
                        FrmMatReturn_Activated("", e);


                        SW.SetFunctionalrights("Quality", "Material Return Inspection");
                        SW.SWFormButtonStatus(this, StrAction);

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }

                        if ( MdlAuto.StrDelete =="0")
                        {
                            MessageBox.Show("Delete Not Allowed",SW.strCompanyName);
                            return;
                        }


                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();
                        DtInc = BL.SelectMatReturnInspection(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "IncNo", "", "", "", "", "", "", "", "");
                        DtMaxInc = BL.SelectMatReturnInspection(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "MaxIncNo", "", "", "", "", "", "", "", "");
                        if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        {
                            string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                            string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                            if (VarInc != VarIncMax)
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;

                            }
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectMatReturnInspection(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "Delete", Convert.ToString(GrdType.CurrentRow.Cells["LocationCode"].Value), "", "", "", "", "", "", "");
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
                DT = BL.SelectMatReturnInspection("", "FillGrid", "", "", "", "", "", SWOT_MFG.MdlAuto.StrAccYearNew, CurrentPageIndex.ToString(), CmbPageSize.Text);

                if (DT.Rows.Count > 0)
                {
                    GrdType.DataSource = DT;
                }
                else
                {
                    GrdType.DataSource = DT;
                    GrdType.Refresh();
                }
                //int row = DT.Rows.Count;
                //GrdType.Rows.Clear();
                //for (int i = 0; i < row; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["InspectionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InspectionDt"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ReturnNo"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationName"].ToString();
                //    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["JobCardNo"].ToString();
                //}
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
                DT = BL.SelectMatReturnInspection("", "FillGrid1", "", "", "", "", "", SWOT_MFG.MdlAuto.StrAccYearNew, "", "");


                if (DT.Rows.Count > 0)
                {
                    GrdType.DataSource = DT;
                }
                else
                {
                    GrdType.DataSource = DT;
                    GrdType.Refresh();
                }

                //int row = DT.Rows.Count;
                //GrdType.Rows.Clear();
                //for (int i = 0; i < row; i++)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["InspectionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InspectionDt"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ReturnNo"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["LocationName"].ToString();
                //    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["JobCardNo"].ToString();
                //}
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
                Callsearch("MatRetInspection");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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
                if (TxtSMRN.Text == "Press F1 For Help")
                {
                    TxtSMRN.Text = "";
                    TxtSMRN.ForeColor = Color.Black;
                }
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
                    Callsearch("MatRetInspection");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    TxtSMRN.Clear();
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MatRetInspection");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
                TxtSMRN.Clear();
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
                if (TxtSMRN.Text.Length == 0)
                {
                    TxtSMRN.Text = "Press F1 For Help";
                    TxtSMRN.ForeColor = Color.LightGray;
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

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtReturnNo1.ForeColor = Color.Gray;
                txtReturnNo1.Text = "Press F1 For Help";
                this.txtReturnNo1.Leave += new System.EventHandler(this.txtReturnNo1_Leave);
                this.txtReturnNo1.Enter += new System.EventHandler(this.txtReturnNo1_Enter);
                txtJobcardNo1.ForeColor = Color.Gray;
                txtJobcardNo1.Text = "Press F1 For Help";
                this.txtJobcardNo1.Leave += new System.EventHandler(this.txtJobcardNo1_Leave);
                this.txtJobcardNo1.Enter += new System.EventHandler(this.txtJobcardNo1_Enter);

                TxtSMRN.Text = "Press F1 For Help";
                this.TxtSMRN.Leave += new System.EventHandler(this.TxtSMRN_Leave);
                this.TxtSMRN.Enter += new System.EventHandler(this.TxtSMRN_Enter);
                txtLocationCode1.ForeColor = Color.Gray;
                txtLocationCode1.Text = "Press F1 For Help";
                this.txtLocationCode1.Leave += new System.EventHandler(this.txtLocationCode1_Leave);
                this.txtLocationCode1.Enter += new System.EventHandler(this.txtLocationCode1_Enter);
              
                txtLocationCode1.Focus();
                   
                FillGrid1();
               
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
                        StrAction = "Update";
                        return;
                    }

                    DataTable DtInc = new DataTable();
                    DataTable DtMaxInc = new DataTable();
                    DtInc = BL.SelectMatReturnInspection(Convert.ToString(TxtLocationCode.Text + "" + TxtRetNo.Text + "/" + TxtAccYear.Text), "IncNo", "", "", "", "", "", "", "", "");
                    DtMaxInc = BL.SelectMatReturnInspection(Convert.ToString(GrdType.CurrentRow.Cells["InspectionNo"].Value), "MaxIncNo", "", "", "", "", "", "", "", "");
                    if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                    {
                        string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        if (VarInc != VarIncMax)
                        {
                            MessageBox.Show("Update not allow", CompanyName);
                            StrAction = "Update";
                            return;

                        }
                    }


                   
                }
                if (ChkQty("") == false)
                {
                    return;
                }

                if (ChkQty("Final") == false)
                {
                    return;
                }

                  if (ChkRejection("") == false)
                {
                    return;
                }



                if (TxtRetNo.Text == "")
                {
                    MessageBox.Show("Rework No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtRetNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (ChkInnerGridRWQty(DtData2) == false)
                        {
                            return;
                        }
                        if (ChkInnerGridRPQty(DtData3) == false)
                        {
                            return;
                        }
                        if (ChkInnerGridScrepQty(DtData4) == false)
                        {
                            return;
                        }
                        if (ChkInnerGridSupplierQty(DtData1) == false)
                        {
                            return;
                        }
                        if (ChkInnerGridSubcontractorQty(DtData5) == false)
                        {
                            return;
                        }
                        if (CmbType.Text == "Material Inspection")
                        {

                            if (ChkPndQtyMatReturn() == false)
                            {
                                return;
                            }
                        }
                        else
                        {
                            if (ChkRetQtyGenMatRet() == false)
                            {
                                return;
                            }
                        }
                        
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

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    StrAction = "Save";
                    SW.SetFunctionalrights("Quality", "Material Return Inspection");
                    SW.SWFormButtonStatus(this, StrAction);
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtData5.Rows.Clear();
                    GrdSubRework.Rows.Clear();
                    GrdReturnToParty.Rows.Clear();
                    GrdRework.Rows.Clear();
                    GrdScrap.Rows.Clear();
                    GrdParty.Rows.Clear();
                    CmbType.Enabled = true;
                    CmbType.Text = "Material Inspection";
                   // FillGrid();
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

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    txtReturnNo1.ForeColor = Color.Gray;
                    txtReturnNo1.Text = "Press F1 For Help";
                    this.txtReturnNo1.Leave += new System.EventHandler(this.txtReturnNo1_Leave);
                    this.txtReturnNo1.Enter += new System.EventHandler(this.txtReturnNo1_Enter);
                    txtJobcardNo1.ForeColor = Color.Gray;
                    txtJobcardNo1.Text = "Press F1 For Help";
                    this.txtJobcardNo1.Leave += new System.EventHandler(this.txtJobcardNo1_Leave);
                    this.txtJobcardNo1.Enter += new System.EventHandler(this.txtJobcardNo1_Enter);
                    TxtSMRN.ForeColor = Color.Gray;
                    TxtSMRN.Text = "Press F1 For Help";
                    this.TxtSMRN.Leave += new System.EventHandler(this.TxtSMRN_Leave);
                    this.TxtSMRN.Enter += new System.EventHandler(this.TxtSMRN_Enter);
                    txtLocationCode1.ForeColor = Color.Gray;
                    txtLocationCode1.Text = "Press F1 For Help";
                    this.txtLocationCode1.Leave += new System.EventHandler(this.txtLocationCode1_Leave);
                    this.txtLocationCode1.Enter += new System.EventHandler(this.txtLocationCode1_Enter);
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid();
                }
                if (StrAction == "Cancel")
                {
                    GrdMatReturn.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    if (TxtLocationCode.Text == "")
                    {
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    }
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbType.Enabled = true;
                    CmbType.Text = "Material Inspection";
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    CmbType.Enabled = true;
                    CmbType.Text = "Material Inspection";
                }
                else if (BtnSubmit.Text == "&Update")
                {
                    CmbType.Enabled = false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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

                CmbType.Text = "Material Inspection";
            }
        }

        private void GrdMatReturn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdMatReturn);
        }

        private void TxtRetBy_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int KeyDown = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("ApprovedBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ApprovedBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspectedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                
                    Callsearch("InspectedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }

        private void TxtInspectedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspectedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspectedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int KeyDown = (int)Keys.F1;
                    if ((int)e.KeyCode == KeyDown)
                    {
                        Callsearch("InspectedBy");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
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

        private void GrdParty_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                 
                    if (GrdParty.CurrentCell.ColumnIndex == 0)
                    {
                        
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                        FrmV.Show(this);
                    }
                   
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdParty_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdParty.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdParty, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                        if (GrdParty.CurrentCell.ColumnIndex == 0)
                        {

                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                            FrmV.Show(this);
                            }
                     
                        else
                        {
                        e.SuppressKeyPress = false;
                        }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdParty);
                }
                SW.SWRowHeaderNo(GrdParty);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdParty_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GrdParty_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdParty);
        }

        private void GrdParty_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdParty);
        }

        private void GrdMatReturn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[15].Value) != "")
                {
                    //if (Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[15].Value).ToString("F0")=="0")
                    //{
                    
                    
                    if (Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[15].Value) > 0)
                    {
                        if (GrdMatReturn.CurrentCell.ColumnIndex == 16)
                        {
                            GrdMatReturn.SendToBack();
                            GrdMatReturn.Visible = false;
                            GrpPartyDetails.Visible = true;
                            GrpScrap.Visible = false;
                            GrpReturnToParty.Visible = false;
                            GrbRework.Visible = false;

                            txtJobCardNo.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[0].Value);
                            txtProductName.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[2].Value);
                            txtItemCode.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[4].Value);
                            TxtItemName.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[5].Value);
                            TxtRejectQty.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[15].Value);
                            GrdParty.Focus();

                            if (ChkInnerData(DtData1, "DtData1", txtItemCode.Text, txtJobCardNo.Text) == true)
                            {
                                FillInnerGrid(DtData1, "DtData1");
                            }

                        }
                    }
                    //else
                    //{
                    //    GrdParty.Rows.Clear();
                    //    DtAllocate1.Clear();
                    //}

                   
                }

                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[13].Value) != "")
                {
                    if (Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[13].Value) > 0)
                    {
                        if (GrdMatReturn.CurrentCell.ColumnIndex == 14)
                        {
                            GrdMatReturn.SendToBack();
                            GrdMatReturn.Visible = false;
                            GrdSubRework.Visible = true;
                            GrpSubRework.Visible = true;
                            GrpReturnToParty.Visible = false;
                            GrbRework.Visible = false;

                            txtSubJobcard.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[0].Value);
                            TxtSubProName.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[2].Value);
                            TxtSubItemcode.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[4].Value);
                            TxtSubItemName.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[5].Value);
                            TxtsubRewQty.Text = Convert.ToString(GrdMatReturn.Rows[GrdMatReturn.CurrentRow.Index].Cells[13].Value);
                            GrdSubRework.Focus();

                            if (ChkInnerDataSubCon(DtData5, "DtData5", TxtSubItemcode.Text, txtSubJobcard.Text) == true)
                            {
                                FillInnerGridSubCon(DtData5, "DtData5");
                            }

                        }
                    }
                    //else
                    //{
                    //    GrdSubRework.Rows.Clear();
                    //    DtAllocate5.Clear();
                    //}

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private bool ChkInnerData(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdParty.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }



        private bool ChkInnerDataSubCon(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData5")
                {
                    GrdSubRework.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData5.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData5.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData5.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }



        private void BtOkRej_Click(object sender, EventArgs e)
        {


            try
            {
                InnerDataDel(DtData1);
                Double qty = Convert.ToDouble(TxtRejectQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdParty.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdParty.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdParty.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdParty.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdParty.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdParty.Rows[i].Cells[2].Value = 0.00;
                        GrdParty.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Return To Party Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdParty.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;
                    DRow1 = DtData1.NewRow();
                    DRow1["InspectionNo"] = Convert.ToString(com);
                    DRow1["JobCardNo"] = Convert.ToString(txtJobCardNo.Text);
                    DRow1["ItemCode"] = Convert.ToString(txtItemCode.Text);
                    DRow1["SupplierCode"] = Convert.ToString(GrdParty.Rows[i].Cells[0].Value);
                    DRow1["ReturnQty"] = Convert.ToString(GrdParty.Rows[i].Cells[2].Value);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                GrpPartyDetails.Visible = false;
                GrdMatReturn.Visible = true;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }


        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String InspNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                 int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["InspectionNo"].ToString() == InspNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["ItemCode"].ToString() == txtItemCode.Text))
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


        private void InnerDataDelSub(DataTable DT1)
        {
            try
            {
                String InspNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1]["InspectionNo"].ToString() == InspNo) && (DtData5.Rows[j - 1]["JobCardNo"].ToString() == txtSubJobcard.Text) && (DtData5.Rows[j - 1]["ItemCode"].ToString() == TxtSubItemcode.Text))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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


        public void DisplaySupplier(String InspNo, String Type)
        {
            try
            {
                try
                {
                    DtData1 = BL.SelectMatReturnInspection(InspNo, Type, "", "", "", "", "", "", "", "");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySubcontractor(String InspNo, String Type)
        {
            try
            {
                try
                {
                    DtData5 = BL.SelectMatReturnInspection(InspNo, Type, "", "", "", "", "", "", "", "");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRework(String InspNo, String Type)
        {
            try
            {
                try
                {
                    DtData2 = BL.SelectMatReturnInspection(InspNo, Type, "", "", "", "", "", "", "", "");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayReturnToParty(String InspNo, String Type)
        {
            try
            {
                try
                {
                    DtData3 = BL.SelectMatReturnInspection(InspNo, Type, "", "", "", "", "", "", "", "");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayScrap(String InspNo, String Type)
        {
            try
            {
                try
                {
                    DtData4 = BL.SelectMatReturnInspection(InspNo, Type, "", "", "", "", "", "", "", "");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    


        private void FillInnerGrid(DataTable DataTab2, String st)
        {
            try
            {
                int a = 0;
                if (CmbType.Text == "General Inspection")
                {
                    a = 4;
                }
                else
                {
                    a = 0;
                }
                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[a].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData1")
                    {
                        GrdParty.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData1.Rows[inti]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[inti]["ItemCode"].ToString() == txtItemCode.Text))
                            {
                                GrdParty.Rows.Add();
                                GrdParty.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["SupplierCode"].ToString();
                                GrdParty.Rows[intr].Cells[1].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DataTab2.Rows[inti]["SupplierCode"].ToString());
                                GrdParty.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["ReturnQty"].ToString();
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

        private void FillInnerGridSubCon(DataTable DataTab2, String st)
        {
            try
            {
                int a = 0;
                if (CmbType.Text == "General Inspection")
                {
                    a = 4;
                }
                else
                {
                    a = 0;
                }
                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[a].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData5")
                    {
                        GrdSubRework.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value)) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value)))
                            {
                                GrdSubRework.Rows.Add();
                                GrdSubRework.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["SubcontractorCode"].ToString();
                                GrdSubRework.Rows[intr].Cells[1].Value = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DataTab2.Rows[inti]["SubcontractorCode"].ToString());
                                GrdSubRework.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["ReworkQty"].ToString();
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



        private void BtnCanclRej_Click(object sender, EventArgs e)
        {
            GrpPartyDetails.Visible = false;
            GrdMatReturn.Visible = true;

        }

        private void TxtRetDt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void SFill()
    {
        try
        {
            //GrdType.Rows.Clear();
            DataTable DT = new DataTable();
            DT = BL.SelectMatReturnInspection(TxtSMRN.Text, "TextChanged", txtLocationCode1.Text, txtReturnNo1.Text, txtJobcardNo1.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");
            GrdType.DataSource = DT;
            //int row = DT.Rows.Count;
            //for (int i = 0; i < row; i++)
            //{
            //    GrdType.Rows.Add();
            //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["InspectionNo"].ToString();
            //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["InspectionDt"]).ToString("dd/MM/yyyy");
            //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["ReturnNo"].ToString();
            //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["LocationCode"].ToString();
            //    GrdType.Rows[i].Cells[4].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DT.Rows[i]["LocationCode"].ToString());
            //    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["JobCardNo"].ToString();
            //}
        }
        catch (Exception ex)
        {
            System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            System.Diagnostics.StackFrame sf = st.GetFrame(0);
            MessageBox.Show(ex.Message.ToString());
        }  
    }



        private void Emp()
        {
            if (txtLocationCode1.Text == "Press F1 For Help")
            {
                txtLocationCode1.Text = "";
            }
            if (txtJobcardNo1.Text == "Press F1 For Help")
            {
                txtJobcardNo1.Text = "";
            }
            if (TxtSMRN.Text == "Press F1 For Help")
            {
                TxtSMRN.Text = "";
            }
            if (txtReturnNo1.Text == "Press F1 For Help")
            {
                txtReturnNo1.Text = "";
            }
           
        }

        private void Emp1()
        {
            if (txtLocationCode1.Text == "")
            {
                txtLocationCode1.ForeColor = Color.Gray;
                txtLocationCode1.Text = "Press F1 For Help";
                this.txtLocationCode1.Leave += new System.EventHandler(this.txtLocationCode1_Leave);
                this.txtLocationCode1.Enter += new System.EventHandler(this.txtLocationCode1_Enter);

            }
            if (txtJobcardNo1.Text == "")
            {
                txtJobcardNo1.ForeColor = Color.Gray;
                txtJobcardNo1.Text = "Press F1 For Help";
                this.txtJobcardNo1.Leave += new System.EventHandler(this.txtJobcardNo1_Leave);
                this.txtJobcardNo1.Enter += new System.EventHandler(this.txtJobcardNo1_Enter);

            }
            if (TxtSMRN.Text == "")
            {
                TxtSMRN.ForeColor = Color.Gray;
                TxtSMRN.Text = "Press F1 For Help";
                this.TxtSMRN.Leave += new System.EventHandler(this.TxtSMRN_Leave);
                this.TxtSMRN.Enter += new System.EventHandler(this.TxtSMRN_Enter);
            }

            if (txtReturnNo1.Text == "")
            {
                txtReturnNo1.ForeColor = Color.Gray;
                txtReturnNo1.Text = "Press F1 For Help";
                this.txtReturnNo1.Leave += new System.EventHandler(this.txtReturnNo1_Leave);
                this.txtReturnNo1.Enter += new System.EventHandler(this.txtReturnNo1_Enter);
            }
            
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            Emp();
            SFill();
            Emp1();
        }

        private void txtLocationCode1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtLocationCode1_Enter(object sender, EventArgs e)
        {
            if (txtLocationCode1.Text == "Press F1 For Help")
            {
                txtLocationCode1.Text = "";
                txtLocationCode1.ForeColor = Color.Black;
            }
        }

        private void txtLocationCode1_Leave(object sender, EventArgs e)
        {
            if (txtLocationCode1.Text.Length == 0)
            {
                txtLocationCode1.Text = "Press F1 For Help";
                txtLocationCode1.ForeColor = Color.LightGray;
            }
        }

        private void txtLocationCode1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtLocationCode1.Clear();
                    txtLocationName1.Clear();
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

        private void txtLocationCode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
                txtLocationName1.Clear();
                txtLocationCode1.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtJobcardNo1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("JobcardNo1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtJobcardNo1_Enter(object sender, EventArgs e)
        {
            if (txtJobcardNo1.Text == "Press F1 For Help")
            {
                txtJobcardNo1.Text = "";
                txtJobcardNo1.ForeColor = Color.Black;
            }
        }

        private void txtJobcardNo1_Leave(object sender, EventArgs e)
        {
            if (txtJobcardNo1.Text.Length == 0)
            {
                txtJobcardNo1.Text = "Press F1 For Help";
                txtJobcardNo1.ForeColor = Color.LightGray;
            }
        }

        private void txtJobcardNo1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("JobcardNo1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtJobcardNo1.Clear();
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

        private void txtJobcardNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobcardNo1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
                txtJobcardNo1.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtReturnNo1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ReturnNo1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtReturnNo1_Enter(object sender, EventArgs e)
        {
            if (txtReturnNo1.Text == "Press F1 For Help")
            {
                txtReturnNo1.Text = "";
                txtReturnNo1.ForeColor = Color.Black;
            }
        }

        private void txtReturnNo1_Leave(object sender, EventArgs e)
        {
            if (txtReturnNo1.Text.Length == 0)
            {
                txtReturnNo1.Text = "Press F1 For Help";
                txtReturnNo1.ForeColor = Color.LightGray;
            }
        }

        private void txtReturnNo1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReturnNo1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                    txtReturnNo1.Clear();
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

        private void txtReturnNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReturnNo1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
                txtReturnNo1.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void Dtp5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(Dtp5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp5_Validated(object sender, EventArgs e)
        {

            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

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

        private void Dtp6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp6_Validated(object sender, EventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void CmbType_SelectedValueChanged(object sender, EventArgs e)
        {
            InspectionType();
        }

        private void InspectionType()
        {
            if (CmbType.Text == "General Inspection")
            {
                lblReturnno.Visible = false;
                lblReturndt.Visible = false;
                LblRejInspNo.Visible = false;
                txtJobCardNo.Visible = false;
                LblRejInspDate.Visible = false;
                txtProductName.Visible = false;
                LblIssueNo.Visible = true;
                LblIssueDate.Visible = true;
                GrdMatReturn.Columns[0].Visible = false;
                GrdMatReturn.Columns[1].Visible = false;
                GrdMatReturn.Columns[2].Visible = false;
                GrdMatReturn.Columns[3].Visible = false;
                GrdMatReturn.Tag = "OOOOSSOOOOOOOOOOOOO";
                TxtIssueNo.Clear();
                TxtIssueDt.Clear();
                GrdMatReturn.Rows.Clear();
            }
            else
            {
                lblReturnno.Visible = true;
                lblReturndt.Visible = true;
                LblRejInspNo.Visible = true;
                txtJobCardNo.Visible = true;
                LblRejInspDate.Visible = true;
                txtProductName.Visible = true;
                LblIssueNo.Visible = false;
                LblIssueDate.Visible = false;
                GrdMatReturn.Columns[0].Visible = true;
                GrdMatReturn.Columns[1].Visible = true;
                GrdMatReturn.Columns[2].Visible = true;
                GrdMatReturn.Columns[3].Visible = true;
                GrdMatReturn.Tag = "SSSOSSOOOOOOOOOOOOO";
                TxtIssueNo.Clear();
                TxtIssueDt.Clear();
                GrdMatReturn.Rows.Clear();
            }
        }

        private void GrdMatReturn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                if (ChkRejection("") == false)
                {
                    return;
                }
                //if (QtyCheck("") == false)
                //{
                //    return;
                //}

                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value) != "")
                {
                    if (GrdMatReturn.CurrentCell.ColumnIndex == 13)
                    {
                        //if (ChkQty1("") == false)
                        //{
                        //    return;
                        //}
                        //else
                        //{

                        if (Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[13].Value) > 0 )
                            {
                                GrdMatReturn.SendToBack();
                                GrdMatReturn.Visible = false;
                                GrpPartyDetails.Visible = false;
                                GrpScrap.Visible = false;
                                GrpReturnToParty.Visible = false;
                                GrbRework.Visible = true;
                                GrbRework.ForeColor = Color.Black;
                                GrdRework.Visible = true;
                                GrbRework.Height = 350;
                                GrbRework.Left = (this.Width / 2) - (GrbRework.Width / 2);
                                GrbRework.Top = (this.Height / 3) - (GrbRework.Height / 3);
                                TxtRwInspNo.Text = TxtRetNo.Text;
                                TxtRwInspDt.Text = TxtRetDt.Text;
                                TxtRwPartCode.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value);
                                string jobcardNo = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                                TxtRwPartName.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[5].Value);
                                TxtInnRewQty.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[13].Value);
                                if (DtData2.Rows.Count >= 1)
                                {
                                    //if (ChkInnerData1(DtData2, "DtData2", TxtRwPartCode.Text, jobcardNo) == true)
                                    //{

                                    FillInnerGridRework(DtData2, "DtData2");
                                }
                            }
                            else
                            {
                                InnerDataDelRP3(DtData2);
                                InnerDataDelSubRW(DtData5);
                                GrdRework.Rows.Clear();
                            }
                       // }
                       
                    }
                    if (GrdMatReturn.CurrentCell.ColumnIndex == 15)
                    {
                        if (Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[15].Value) > 0)
                        {
                            GrdMatReturn.SendToBack();
                            GrdMatReturn.Visible = false;
                            GrpPartyDetails.Visible = false;
                            GrpScrap.Visible = false;
                            GrpReturnToParty.Visible = false;
                            GrpReturnToParty.Visible = true;
                            GrpReturnToParty.ForeColor = Color.Black;
                            GrdReturnToParty.Visible = true;
                            GrpReturnToParty.Height = 350;
                            GrpReturnToParty.Left = (this.Width / 2) - (GrpReturnToParty.Width / 2);
                            GrpReturnToParty.Top = (this.Height / 3) - (GrpReturnToParty.Height / 3);
                            TxtReturnInsNo.Text = TxtRetNo.Text;
                            TxtReturnInsDt.Text = TxtRetDt.Text;
                            TxtReturnPartCode.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value);
                            TxtRetPartName.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[5].Value);
                            ReturnQty.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[15].Value);
                            if (DtData3.Rows.Count >= 1)
                            {
                                FillInnerGridReturnTo(DtData3, "DtData3");
                            }
                        }
                        else
                        {
                            InnerDataDelRP1(DtData3);
                            InnerDataDelRP2(DtData1);
                            GrdReturnToParty.Rows.Clear();
                        }

                       
                    }

                    if (GrdMatReturn.CurrentCell.ColumnIndex == 17)
                    {
                        if (Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[17].Value) > 0)
                        {
                            GrdMatReturn.SendToBack();
                            GrdMatReturn.Visible = false;
                            GrpPartyDetails.Visible = false;
                            GrpScrap.Visible = true;
                            GrdScrap.Visible = true;
                            GrpReturnToParty.Visible = false;
                            GrpScrap.ForeColor = Color.Black;

                            GrpScrap.Height = 350;
                            GrpScrap.Left = (this.Width / 2) - (GrpScrap.Width / 2);
                            GrpScrap.Top = (this.Height / 3) - (GrpScrap.Height / 3);
                            TxtscrapInsNo.Text = TxtRetNo.Text;
                            TxtScrapInsDt.Text = TxtRetDt.Text;
                            TxtScrapInsPartCode.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value);
                            TxtScrapPartName.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[5].Value);
                            TxtScrapQty.Text = Convert.ToString(GrdMatReturn.CurrentRow.Cells[17].Value);
                            if (DtData4.Rows.Count >= 1)
                            {
                                FillInnerGridScrap(DtData4, "DtData4");
                            }
                        }
                        else
                        {
                            InnerDataDelRP4(DtData4);
                            GrdScrap.Rows.Clear();
                        }

                    }

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        //private bool ChkInnerData1(DataTable DataTab, String st, string RetCode, string JobCardNo)
        //{

        //    bool ChkInnerData = false;

        //    if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value) != String.Empty)
        //    {
        //        String str = null;
        //        str = DataTab.ToString();
        //        if (st == "DtData2")
        //        {
        //            GrdRework.Rows.Clear();
        //            int inti = 0;
        //            int intj = 0;
        //            intj = DataTab.Rows.Count;
        //            int intr = 0;
        //            intr = 0;

        //            for (inti = 0; inti <= intj - 1; inti++)
        //            {
        //                if (((DtData2.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData2.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
        //                {

        //                    ChkInnerData = true;
        //                    intr += 1;
        //                }
        //            }
        //        }
        //    }

        //    return ChkInnerData;

        //}
        private void FillInnerGridRework(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[13].Value)!= string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdRework.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData2.Rows[inti]["ItemCode"].ToString()==Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value))
                            {
                                GrdRework.Rows.Add();
                                GrdRework.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRework.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRework.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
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

        private void FillInnerGridReturnTo(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[15].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData3")
                    {
                        GrdReturnToParty.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData3.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData3.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value))
                            {
                                GrdReturnToParty.Rows.Add();
                                GrdReturnToParty.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdReturnToParty.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdReturnToParty.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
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

        private void FillInnerGridScrap(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdMatReturn.CurrentRow.Cells[17].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData4")
                    {
                        GrdScrap.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData4.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value))
                            {
                                GrdScrap.Rows.Add();
                                GrdScrap.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdScrap.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdScrap.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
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

        private void BtnOkRew_Click(object sender, EventArgs e)
        {
            try
            {
                try
                {
                    InnerDataDelRW(DtData2);
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[13].Value);
                    for (int i = 0; i < GrdRework.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdRework.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                    for (int i = 0; i < GrdRework.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdRework.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRework.Rows[i].Cells[0].Value) == null)
                        {
                            MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                            GrdRework.Rows[i].Cells[2].Value = 0.00;
                            GrdRework.Rows.Clear();
                            goto Skip;
                        }
                        else
                        {
                            if (Convert.ToDouble(VntQty) != a)
                            {
                                MessageBox.Show("Total Quantity mismatch with Rework Quantity:" + VntQty);
                                return;
                            }
                        }
                    }
                    for (int i = 0; i < GrdRework.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;
                        string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                        DRow2 = DtData2.NewRow();
                        DRow2["InspectionNo"] = Convert.ToString(com);
                        DRow2["JobCardNo"] = jobcard;
                        DRow2["ItemCode"] = TxtRwPartCode.Text;
                        DRow2["ReasonCode"] = Convert.ToString(GrdRework.Rows[i].Cells[0].Value);
                        DRow2["ReasonName"] = Convert.ToString(GrdRework.Rows[i].Cells[1].Value);
                        DRow2["Qty"] = Convert.ToString(GrdRework.Rows[i].Cells[2].Value);
                        DRow2["Type"] = "Rework";
                        DRow2["SlNo"] = Convert.ToInt32(i + 1);
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;
                    }
                    GrbRework.Visible = false;
                    GrdMatReturn.Visible = true;
                   Skip:
                    return;
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
           }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InnerDataDelRW(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                       
                        if ((DtData2.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData2.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData2.Rows[j - 1]["ItemCode"].ToString() == TxtRwPartCode.Text))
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


        private void InnerDataDelF2RW(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1][0].ToString() == VntInspNo) && (DtData2.Rows[j - 1][1].ToString() == ReasonCode))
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
        private void InnerDataDelRP(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData3.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData3.Rows[j - 1]["ItemCode"].ToString() == TxtReturnPartCode.Text))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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


        private void InnerDataDelRP1(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData3.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData3.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value)))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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



        private void InnerDataDelRP3(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData2.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData2.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value)))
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


        private void InnerDataDelRP2(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData1.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value)))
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

        private void InnerDataDelSubRW(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData5.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData5.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value)))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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



        private void InnerDataDelRP4(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData4.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData4.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdMatReturn.CurrentRow.Cells[4].Value)))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void InnerDataDelF2RP(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
               
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData3.Rows[j - 1][0].ToString() == VntInspNo) && (DtData3.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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

        private void InnerDataDelSC(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1]["InspectionNo"].ToString() == InspectionNo) && (DtData4.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData4.Rows[j - 1]["ItemCode"].ToString() == TxtScrapInsPartCode.Text))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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


        private void InnerDataDelF2SC(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1][0].ToString() == VntInspNo) && (DtData4.Rows[j - 1][1].ToString() == ReasonCode))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void BtnCancelRew_Click(object sender, EventArgs e)
        {
            GrbRework.Visible = false;
            GrdMatReturn.Visible = true;
            GrbRework.Visible = false;
            GrdRework.Rows.Clear();
            MainVisibleStatus("Enable");
        }

        private void BtnReturnParOK_Click(object sender, EventArgs e)
        {
           
                try
                {
                    InnerDataDelRP(DtData3);
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[15].Value);
                    for (int i = 0; i < GrdReturnToParty.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdReturnToParty.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                    for (int i = 0; i < GrdReturnToParty.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdReturnToParty.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReturnToParty.Rows[i].Cells[0].Value) == null)
                        {
                            MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                            GrdReturnToParty.Rows[i].Cells[2].Value = 0.00;
                            GrdReturnToParty.Rows.Clear();
                            goto Skip;
                        }
                        else
                        {
                            if (Convert.ToDouble(VntQty) != a)
                            {
                                MessageBox.Show("Total Quantity mismatch with Return To Party Quantity:" + VntQty);
                                return;
                            }
                        }
                    }
                    for (int i = 0; i < GrdReturnToParty.RowCount - 1; i++)
                    {
                        String com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;
                        string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                        DRow3 = DtData3.NewRow();
                        DRow3["InspectionNo"] = Convert.ToString(com);
                        DRow3["JobCardNo"] = jobcard;
                        DRow3["ItemCode"] = TxtReturnPartCode.Text;
                        DRow3["ReasonCode"] = Convert.ToString(GrdReturnToParty.Rows[i].Cells[0].Value);
                        DRow3["ReasonName"] = Convert.ToString(GrdReturnToParty.Rows[i].Cells[1].Value);
                        DRow3["Qty"] = Convert.ToString(GrdReturnToParty.Rows[i].Cells[2].Value);
                        DRow3["Type"] = "ReturnToParty";
                        DRow3["SlNo"] = Convert.ToInt32(i + 1);
                        DtData3.Rows.Add(DRow3);
                        DtAllocate3 = DtData3;
                    }
                    GrpReturnToParty.Visible = false;
                    GrdMatReturn.Visible = true;
                Skip:
                    return;
                }
                catch (Exception Ex)
                {
                    MessageBox.Show(Ex.Message.ToString());
                }
           
        }

        private void BtnReturnPartyCancel_Click(object sender, EventArgs e)
        {
            GrpReturnToParty.Visible = false;
            GrdMatReturn.Visible = true;
            GrdReturnToParty.Rows.Clear();
            MainVisibleStatus("Enable");
        }

        private void BtnScrapOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelSC(DtData4);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(GrdMatReturn.CurrentRow.Cells[17].Value);
                for (int i = 0; i < GrdScrap.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdScrap.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdScrap.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdScrap.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdScrap.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdScrap.Rows[i].Cells[2].Value = 0.00;
                        GrdScrap.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Scrap Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdScrap.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;
                    string jobcard = Convert.ToString(GrdMatReturn.CurrentRow.Cells[0].Value);
                    DRow4 = DtData4.NewRow();
                    DRow4["InspectionNo"] = Convert.ToString(com);
                    DRow4["JobCardNo"] = jobcard;
                    DRow4["ItemCode"] = TxtScrapInsPartCode.Text;
                    DRow4["ReasonCode"] = Convert.ToString(GrdScrap.Rows[i].Cells[0].Value);
                    DRow4["ReasonName"] = Convert.ToString(GrdScrap.Rows[i].Cells[1].Value);
                    DRow4["Qty"] = Convert.ToString(GrdScrap.Rows[i].Cells[2].Value);
                    DRow4["Type"] = "Scrap";
                    DRow4["SlNo"] = Convert.ToInt32(i + 1);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
                GrpScrap.Visible = false;
                GrdMatReturn.Visible = true;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnScrapCancel_Click(object sender, EventArgs e)
        {
            GrpScrap.Visible = false;
            GrdMatReturn.Visible = true;
            GrdScrap.Rows.Clear();
            MainVisibleStatus("Enable");
        }

        private void GrdRework_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("MatInspRW");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdRework.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
                LblInsRow3.Visible = true;
                if (Convert.ToString(GrdRework.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRework.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRework.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRework_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRework.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = false;

                }
                LblInsRow3.Visible = false;

                if (GrdRework.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRework_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdRework.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdRework, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRework.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("MatInspRW");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                        FrmV.ShowDialog(this);
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                    if ((int)e.KeyCode == (int)Keys.F2)
                    {
                        String ResonCode;
                        ResonCode = Convert.ToString(GrdRework.CurrentRow.Cells[0].Value);
                        SW.STRowDelete(GrdRework);
                        InnerDataDelF2RW(DtData2, ResonCode);
                    }
                    if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdRework.Rows.Insert(GrdRework.CurrentRow.Index, DataGrid);
                    }
                
                SW.SWRowHeaderNo(GrdRework);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRework_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRework);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status)
        {
            try
            {
                if (Status == "Disable")
                {
                    foreach (Control ReadOblyFl in this.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = false;
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = false;
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = false;
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = false;
                    }
                }
                else if (Status == "Enable")
                {
                    foreach (Control ReadOblyFl in this.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = true;
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = true;
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = true;
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = true;
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdReturnToParty_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReturnToParty.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("MatInspRP");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReturnToParty_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReturnToParty.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdReturnToParty.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
                LblInsRow3.Visible = true;
                if (Convert.ToString(GrdReturnToParty.CurrentRow.Cells[0].Value) == "")
                {
                    GrdReturnToParty.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdReturnToParty.CurrentRow.Cells[2].ReadOnly = false;
                }
            }

            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private void GrdReturnToParty_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReturnToParty.CurrentCell.ColumnIndex == 0)
                {
                    label17.Visible = false;

                }
                label11.Visible = false;

                if (GrdReturnToParty.RowCount > 1)
                {
                    label19.Visible = true;
                }
                else
                {
                    label19.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdReturnToParty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdReturnToParty.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdReturnToParty, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReturnToParty.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("MatInspRP");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                        FrmV.ShowDialog(this);
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                    if ((int)e.KeyCode == (int)Keys.F2)
                    {
                        String ResonCode;
                        ResonCode = Convert.ToString(GrdReturnToParty.CurrentRow.Cells[0].Value);
                        SW.STRowDelete(GrdReturnToParty);
                        InnerDataDelF2RP(DtData3, ResonCode);
                    }
                    if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdReturnToParty.Rows.Insert(GrdReturnToParty.CurrentRow.Index, DataGrid);
                    }
                
                SW.SWRowHeaderNo(GrdReturnToParty);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReturnToParty_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdReturnToParty);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdScrap_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdScrap.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("MatInspSC");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdScrap_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdScrap.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdScrap.RowCount > 1)
                {
                    LblDelRow2.Visible = true;
                }
                else
                {
                    LblDelRow2.Visible = false;
                }
                LblInsRow3.Visible = true;
                if (Convert.ToString(GrdScrap.CurrentRow.Cells[0].Value) == "")
                {
                    GrdScrap.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdScrap.CurrentRow.Cells[2].ReadOnly = false;
                }
            }

            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdScrap_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdScrap.CurrentCell.ColumnIndex == 0)
                {
                   
                    label25.Visible = false;

                }
            
                lblSubinsert.Visible = false;

                if (GrdScrap.RowCount > 1)
                {
                    label27.Visible = true;
                }
                else
                {
                    label27.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdScrap_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdScrap.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdScrap, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdScrap.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("MatInspSC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                        FrmV.ShowDialog(this);
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                    if ((int)e.KeyCode == (int)Keys.F2)
                    {
                        String ResonCode;
                        ResonCode = Convert.ToString(GrdScrap.CurrentRow.Cells[0].Value);
                        SW.STRowDelete(GrdScrap);
                        InnerDataDelF2SC(DtData4, ResonCode);
                    }
                    if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdRework.Rows.Insert(GrdScrap.CurrentRow.Index, DataGrid);
                    }
                
                SW.SWRowHeaderNo(GrdScrap);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdScrap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdScrap);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        private bool ChkInnerGridRWQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdMatReturn.Rows.Count-1; i++)
                {
                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) > 0)
                    {
                        ItemCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        Schqty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text +
                                "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Rework Quantity and Inner Quantity in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private bool ChkInnerGridRPQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) > 0)
                    {
                        ItemCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        Schqty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData3.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text +
                                "/" + TxtAccYear.Text.Trim()) & (DtData3.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Return To Party  and Inner Quantity in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private bool ChkInnerGridScrepQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                {
                    //if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value) > 0)
                    //{
                        ItemCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        Schqty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[17].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text +
                                "/" + TxtAccYear.Text.Trim()) & (DtData4.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["Qty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Scrap Quantity and Inner Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

       private bool ChkInnerGridSupplierQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value) > 0)
                    {

                    txtJobCardNo.Text = Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value);
                    txtItemCode.Text = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);

                        ItemCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        Schqty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[15].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text +
                                "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ReturnQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("ReturnTo Party Quantity and Supplier Inner Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }



        private void Clear(DataTable DAllocate)
       {
              DAllocate.Rows.Clear();

       }


        private void BtnSubOk_Click(object sender, EventArgs e)
        {

            try
            {
                InnerDataDelSub(DtData5);
                Double qty = Convert.ToDouble(TxtsubRewQty.Text);
                Double count = 0.0;
                Double a = 0.0;
                for (int i = 0; i < GrdSubRework.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdSubRework.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdSubRework.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdSubRework.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdSubRework.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Subcontractor Code should not be empty", SW.strCompanyName);
                        GrdSubRework.Rows[i].Cells[2].Value = 0.00;
                        GrdSubRework.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (qty != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rework Quantity::" + qty, SW.strCompanyName);
                            return;
                        }
                    }
                }

                for (int i = 0; i < GrdSubRework.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text;
                    DRow5 = DtData5.NewRow();
                    DRow5["InspectionNo"] = Convert.ToString(com);
                    DRow5["JobCardNo"] = Convert.ToString(txtSubJobcard.Text);
                    DRow5["ItemCode"] = Convert.ToString(TxtSubItemcode.Text);
                    DRow5["SubcontractorCode"] = Convert.ToString(GrdSubRework.Rows[i].Cells[0].Value);
                    DRow5["ReworkQty"] = Convert.ToString(GrdSubRework.Rows[i].Cells[2].Value);
                    DRow5["SlNo"] = Convert.ToInt32(i + 1);
                    DtData5.Rows.Add(DRow5);
                    DtAllocate5 = DtData5;
                }
                GrpSubRework.Visible = false;
                GrdMatReturn.Visible = true;
             Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnSubCancel_Click(object sender, EventArgs e)
        {
            GrpSubRework.Visible = false;
            GrdSubRework.Visible = false;
            GrdMatReturn.Visible = true;
        }

        private void GrdSubRework_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSubRework_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdSubRework.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("Subcontractor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                    FrmV.ShowDialog(this);
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSubRework_Enter(object sender, EventArgs e)
        {
           
        }

        private void GrdSubRework_Leave(object sender, EventArgs e)
        {
          
        }

        private void GrdSubRework_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdSubRework.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdSubRework, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdSubRework.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Subcontractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatReturnInspection");
                        FrmV.ShowDialog(this);
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSubRework);
                }
                SW.SWRowHeaderNo(GrdSubRework);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GrdSubRework_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void GrdSubRework_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSubRework);
        }

        private void GrdSubRework_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSubRework);
        }

        private void GrdSubRework_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSubRework.CurrentCell.ColumnIndex == 0)
                {
                    lblsubF1.Visible = true;
                }
                if (GrdSubRework.RowCount > 1)
                {
                    lblsubDelete.Visible = true;
                }
                else
                {
                    lblsubDelete.Visible = false;
                }
                lblSubinsert.Visible = true;
                if (Convert.ToString(GrdSubRework.CurrentRow.Cells[0].Value) == "")
                {
                    GrdSubRework.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdSubRework.CurrentRow.Cells[2].ReadOnly = false;
                }
            }

            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdSubRework_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSubRework.CurrentCell.ColumnIndex == 0)
                {

                    lblsubF1.Visible = true;

                }

                lblSubinsert.Visible = true;

                if (GrdSubRework.RowCount > 1)
                {
                    lblsubDelete.Visible = true;
                }
                else
                {
                    lblsubDelete.Visible = false;
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }

        private bool ChkInnerGridSubcontractorQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value) > 0)
                    {

                        txtJobCardNo.Text = Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value);
                        txtItemCode.Text = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);

                        ItemCode = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                        Schqty = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[13].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["InspectionNo"].ToString() == TxtLocationCode.Text + TxtRetNo.Text +
                                "/" + TxtAccYear.Text.Trim()) & (DtData5.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["ReworkQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Schqty != SchDtQty)
                        {
                            MessageBox.Show("Rework Quantity for  Subcontractor Inner Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        SchDtQty = 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }

        private void GrpSubRework_Enter(object sender, EventArgs e)
        {

        }


        private bool ChkPndQtyMatReturn()
        {
            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataTable DBData = new DataTable();
            DataTable DBData1 = new DataTable();
            DataRow DRow1;
            DataRow DRow;
            DBData1.Columns.Add(new DataColumn("ReturnNo", typeof(string)));
            DBData1.Columns.Add(new DataColumn("JobcardNo", typeof(string)));
            DBData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DBData1.Columns.Add(new DataColumn("ReturnQty", typeof(double)));

            for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
            {
                DRow = DBData1.NewRow();
                DRow["ReturnNo"] = Convert.ToString(TxtIssueNo.Text);
                DRow["JobcardNo"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                DRow["ReturnQty"] = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[6].Value);
                DBData1.Rows.Add(DRow);
            }

            DTMain.Columns.Add(new DataColumn("RetNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("JobNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("Item", typeof(string)));
            DTMain.Columns.Add(new DataColumn("RetQty", typeof(double)));
            try
            {

                for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                {

                    if (BtnSubmit.Text == "&Submit")
                    {

                        DBData = BL.SelectMatReturnInspection(TxtIssueNo.Text, "CheckMatretSubmit", TxtLocationCode.Text, Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value), Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value), "", "", MdlAuto.StrAccFinalDate, "", "");
                    }
                    else
                    {
                        DBData = BL.SelectMatReturnInspection(TxtIssueNo.Text, "CheckMatretUpdate", TxtLocationCode.Text, Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value), Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value), TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text, "", MdlAuto.StrAccFinalDate, "", "");
                    }
                    if (DBData.Rows.Count > 0)
                    {
                        DRow1 = DTMain.NewRow();
                        DRow1["RetNo"] = DBData.Rows[0]["ReturnNo"].ToString();
                        DRow1["JobNo"] = DBData.Rows[0]["JObCardNo"].ToString();
                        DRow1["Item"] = DBData.Rows[0]["ItemCode"].ToString();
                        DRow1["RetQty"] = DBData.Rows[0]["ReturnQty"].ToString();
                        DTMain.Rows.Add(DRow1);
                        DBData.Rows.Clear();
                    }
                }

                if (DTMain.Rows.Count > 0)
                {
                    for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                    {
                        if (DTMain.Rows[i]["Item"].ToString() != "")
                        {
                            var Results = from row in DTMain.AsEnumerable()
                                          where ((row.Field<string>("Item") == Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value) && (row.Field<string>("RetNo") == Convert.ToString(TxtIssueNo.Text)) && (row.Field<string>("JobNo") == Convert.ToString(GrdMatReturn.Rows[i].Cells[0].Value))))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DBData1.AsEnumerable()
                                              where ((row.Field<string>("ItemCode") == DTMain.Rows[i]["Item"].ToString()) && (row.Field<string>("ReturnNo") == DTMain.Rows[i]["RetNo"].ToString()) && (row.Field<string>("JobcardNo") == DTMain.Rows[i]["JobNo"].ToString()))
                                              group row by new { ItemCode = row.Field<string>("ItemCode"), RetNo = row.Field<string>("ReturnNo"), jobNo = row.Field<string>("JobcardNo") } into grp
                                              select new
                                              {
                                                  ItemCode = grp.Key.ItemCode,
                                                  RetNo = grp.Key.RetNo,
                                                  jobNo = grp.Key.jobNo,
                                                  PndQty = grp.Sum(r => r.Field<double>("ReturnQty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("ItemCode", typeof(string));
                                dt.Columns.Add("JobNo", typeof(string));
                                dt.Columns.Add("RetNo", typeof(string));
                                dt.Columns.Add("RetQty", typeof(double));

                                foreach (var item in newSort)
                                {
                                    dt.Rows.Add(item.ItemCode, item.RetNo, item.jobNo, item.PndQty);
                                }

                                if (Convert.ToDouble(DTMain.Rows[i]["RetQty"].ToString()) != Convert.ToDouble(dt.Rows[0]["RetQty"].ToString()))
                                {
                                    int k = i + 1;
                                    MessageBox.Show("This Item " + DTMain.Rows[i]["Item"].ToString() + " Pnd Qty is Mismatched,Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    ChkQty = false;
                                    return false;
                                }

                            }
                            else
                            {
                                int k = i + 1;
                                MessageBox.Show("This Item Code " + Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value) + " is already Used,Please Refresh The Process : ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }



                        }
                    }
                }
                else
                {
                    DTMain.Rows.Clear();
                    MessageBox.Show("This Items are already Used,Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
                MessageBox.Show("Please Contact Administrator!!!");
                return false;
            }
            return ChkQty;
        }

        private bool ChkRetQtyGenMatRet()
        {
            bool ChkQty = true;
            DataTable DTMain = new DataTable();
            DataTable DBData = new DataTable();
            DataTable DBData1 = new DataTable();
            DataRow DRow1;
            DataRow DRow;
            DBData1.Columns.Add(new DataColumn("IssueNo", typeof(string)));
            DBData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DBData1.Columns.Add(new DataColumn("ReturnQty", typeof(double)));

            for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
            {
                DRow = DBData1.NewRow();
                DRow["IssueNo"] = Convert.ToString(TxtIssueNo.Text);
                DRow["ItemCode"] = Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value);
                DRow["ReturnQty"] = Convert.ToDouble(GrdMatReturn.Rows[i].Cells[6].Value);
                DBData1.Rows.Add(DRow);
            }

            DTMain.Columns.Add(new DataColumn("issNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("Item", typeof(string)));
            DTMain.Columns.Add(new DataColumn("RetQty", typeof(double)));
            try
            {

                for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                {

                    if (BtnSubmit.Text == "&Submit")
                    {

                        DBData = BL.SelectMatReturnInspection(TxtIssueNo.Text, "CheckGenMatretSubmit", TxtLocationCode.Text, "", Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value), "", "", MdlAuto.StrAccFinalDate, "", "");
                    }
                    else
                    {
                        DBData = BL.SelectMatReturnInspection(TxtIssueNo.Text, "CheckGenMatretUpdate", TxtLocationCode.Text, "", Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value), TxtLocationCode.Text + TxtRetNo.Text + "/" + TxtAccYear.Text, "", MdlAuto.StrAccFinalDate, "", "");
                    }
                    if (DBData.Rows.Count > 0)
                    {
                        DRow1 = DTMain.NewRow();
                        DRow1["issNo"] = DBData.Rows[0]["IssueNo"].ToString();
                        DRow1["Item"] = DBData.Rows[0]["ItemCode"].ToString();
                        DRow1["RetQty"] = DBData.Rows[0]["ReturnQty"].ToString();
                        DTMain.Rows.Add(DRow1);
                        DBData.Rows.Clear();
                    }
                }

                if (DTMain.Rows.Count > 0)
                {
                    for (int i = 0; i < GrdMatReturn.Rows.Count - 1; i++)
                    {
                        if (DTMain.Rows[i]["Item"].ToString() != "")
                        {
                            var Results = from row in DTMain.AsEnumerable()
                                          where ((row.Field<string>("Item") == Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value) && (row.Field<string>("issNo") == Convert.ToString(TxtIssueNo.Text))))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                var newSort = from row in DBData1.AsEnumerable()
                                              where ((row.Field<string>("ItemCode") == DTMain.Rows[i]["Item"].ToString()) && (row.Field<string>("IssueNo") == DTMain.Rows[i]["issNo"].ToString()))
                                              group row by new { ItemCode = row.Field<string>("ItemCode"), RetNo = row.Field<string>("IssueNo") } into grp
                                              select new
                                              {
                                                  ItemCode = grp.Key.ItemCode,
                                                  RetNo = grp.Key.RetNo,
                                                  PndQty = grp.Sum(r => r.Field<double>("ReturnQty"))
                                              };


                                DataTable dt = new DataTable();
                                dt.Columns.Add("ItemCode", typeof(string));
                                dt.Columns.Add("issNo", typeof(string));
                                dt.Columns.Add("RetQty", typeof(double));

                                foreach (var item in newSort)
                                {
                                    dt.Rows.Add(item.ItemCode, item.RetNo, item.PndQty);
                                }

                                if (Convert.ToDouble(DTMain.Rows[i]["RetQty"].ToString()) != Convert.ToDouble(dt.Rows[0]["RetQty"].ToString()))
                                {
                                    int k = i + 1;
                                    MessageBox.Show("This Item " + DTMain.Rows[i]["Item"].ToString() + " Pnd Qty is Mismatched,Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    ChkQty = false;
                                    return false;
                                }

                            }
                            else
                            {
                                int k = i + 1;
                                MessageBox.Show("This Item Code " + Convert.ToString(GrdMatReturn.Rows[i].Cells[4].Value) + " is already Used,Please Refresh The Process : ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }



                        }
                    }
                }
                else
                {
                    DTMain.Rows.Clear();
                    MessageBox.Show("This Items are already Used,Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
                MessageBox.Show("Please Contact Administrator!!!");
                return false;
            }
            return ChkQty;
        }

        private void GrdMatReturn_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            SW.CopyAndPasteErrorHandle("", GrdMatReturn, e);
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");

                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }
                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(GrdType.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid();
            TxtPageNo_Validated("", e);
            BtnShowAll.Focus();
        }



        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMatReturnInspection("", "FillGrid1", "", "", "", "", "", SWOT_MFG.MdlAuto.StrAccYearNew, "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

    }        
}
