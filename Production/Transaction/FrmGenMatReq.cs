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
    public partial class FrmGenMatReq : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();    
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;     
        SqlConnection con;
        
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

        public FrmGenMatReq()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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
       
        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //IncNo = SW.SWGetMaxCode("Tbl_GenMatReqHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    IncNo = SW.SWGetMaxCode("Tbl_GenMatReqHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtReqNo.Text ="GNR"+ Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtReqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtReqDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtReqDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    TxtReqDate.ReadOnly = true;
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtDepName.Focus();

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
                    IncNo = SW.SWGetMaxCode("Tbl_GenMatReqHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtReqNo.Text = "GNR" + Convert.ToString(string.Format("{0:D5}", IncNo));
             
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
                string com = TxtReqNo.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("RequestNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("Quantity", typeof(double)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("RequestedFor", typeof(string)));
                DtData.Columns.Add(new DataColumn("StockInHand", typeof(double)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdMatReq.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["RequestNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtReqNo.Text + '/' + TxtAccYear.Text);
                    DRow["ItemCode"] = Convert.ToString(GrdMatReq.Rows[i].Cells[2].Value);
                    DRow["Quantity"] = Convert.ToDouble(GrdMatReq.Rows[i].Cells[4].Value);
                    DRow["UOM"] = Convert.ToString(GrdMatReq.Rows[i].Cells[5].Value);
                    DRow["RequestedFor"] = Convert.ToString(GrdMatReq.Rows[i].Cells[6].Value);
                    DRow["StockInHand"] = Convert.ToDouble(GrdMatReq.Rows[i].Cells[7].Value);
                    DRow["Remarks"] = Convert.ToString(GrdMatReq.Rows[i].Cells[8].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }

                DtInsert = BL.GenMatReq(Convert.ToString(TxtLocationCode.Text + "" + TxtReqNo.Text + "/" + TxtAccYear.Text), TxtReqDate.Text, IncNo,
                TxtAccYear.Text, TxtReqBy.Text, TxtAppBy.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, TxtLocationCode.Text,TxtDepCode.Text,CmbType.Text,CmpReqType.Text);
               
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        //ShowRpt();
                        FrmRptView frmrep = new FrmRptView("Reports\\GenMaterialRequest.rpt", ("({Tbl_GenMatReqHd.RequestNo} = '") + TxtLocationCode.Text + "" + TxtReqNo.Text + "/" + TxtAccYear.Text + "')", "Bt", "", "", 0, "");
                        frmrep.Show();
                        frmrep.BringToFront();
                    }
                     
                    
                    DtData.Rows.Clear();           
                    GrdMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "General Request");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    GrdMatReq.Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtReqBy.Text = MdlAuto.StrUserName;
                    CmbType.Text = "General";
                    CmbType.Enabled = true;
                    CmpReqType.Enabled = true;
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
                    case "GeneralMatReq":
                        SW.SWComSearch("select distinct  a.RequestNo,a.RequestDate,b.DepartmentName,a.RequestedBy from Tbl_GenMatReqHd a,Tbl_DepartmentMaster b where a.DepartmentCode=b.DepartmentCode  and a.AccYear='"+MdlAuto.StrAccYear+"'  ", "GeneralMatReq", "a.RequestNo", "a.RequestDate", this, "Where", "Request No", "Request Date", "Desc", "b.DepartmentName", "Department Name", "a.RequestedBy", "Requested By", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Employee":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Employee1":
                        SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employee1", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Group":
                        SW.SWComSearch("select GroupCode,GroupName from Tbl_Group", "Group", "GroupCode", "GroupName", this, "", "Group Code", "Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Material":
                        if (CmpReqType.Text != "")
                        {
                            if (CmpReqType.Text == "ReturnToParty")
                            {
                                SW.SWComSearch("select  distinct a.ItemCode,b.ItemName,a.Uom,b.CustomerPartNo  from Tbl_PartyReturnStock a,Tbl_ItemHd b where b.ItemCode=left(a.itemCode,12)   and a.LocationCode='" + TxtLocationCode.Text + "' ", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmpReqType.Text == "Rework")
                            {
                                SW.SWComSearch("select  distinct  a.PartCode,b.ItemName,a.Uom,b.CustomerPartNo  from Tbl_ReWorkStock a,Tbl_ItemHd b where b.ItemCode=left(a.PartCode,12)  and a.LocationCode='" + TxtLocationCode.Text + "'", "Material", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmpReqType.Text == "Scrap")
                            {
                                SW.SWComSearch("select  distinct  a.ItemCode,b.ItemName,a.Uom,b.CustomerPartNo  from tbl_scrapstock a,Tbl_ItemHd b where b.ItemCode=left(a.ItemCode,12)   and a.LocationCode='" + TxtLocationCode.Text + "'", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (CmpReqType.Text == "ToolStock")
                            {
                                SW.SWComSearch("select  distinct  a.ItemCode,b.ItemName,a.Uom,b.CustomerPartNo  from Tbl_ItemStock a,Tbl_ItemHd b where b.ItemCode=left(a.ItemCode,12) and Substring(b.ItemCode,1,2)='TO'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Material", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where ItemCode in(select distinct ItemCode  from Tbl_ItemApproval)", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                           // SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where ItemCode in(select distinct ItemCode  from Tbl_ItemApproval)", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Inactivate=0 ", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Location":
                         String StrSql = "SELECT distinct A.LocationCode , B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Department":
                        SW.SWComSearch("select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster ", "Department", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "GeneralMatReq":
                        TxtSReq .Text  = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "Department":
                        TxtDepCode.Text = FrmView.listvar;
                        TxtDepName.Text = FrmView.ListSubVar;
                        break;

                    case "Employee":
                        TxtReqBy.Text = FrmView.ListSubVar;
                        TxtAppBy.Focus();
                        break;

                    case "Employee1":
                        TxtAppBy.Text = FrmView.ListSubVar;
                        GrdMatReq.Focus();
                        break;

                    case "Group":
                        int RowCount = GrdMatReq.RowCount;
                         if ((GrdMatReq.CurrentCell.RowIndex + 1) == RowCount)
                         {
                             RowCount = GrdMatReq.RowCount;
                             GrdMatReq.Rows.Add();
                             GrdMatReq.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                             GrdMatReq.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                             GrdMatReq.Rows[RowCount - 1].Cells[2].Selected = true;
                             GrdMatReq.CurrentCell = GrdMatReq.Rows[RowCount - 1].Cells[2];
                         }
                         else
                         {
                             GrdMatReq.CurrentRow.Cells[0].Value = FrmView.listvar;
                             GrdMatReq.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                             GrdMatReq.CurrentRow.Cells[2].Selected = true;
                             GrdMatReq.CurrentCell = GrdMatReq.CurrentRow.Cells[2];
                         }
                        break;

                    case "Material":
                         RowCount = GrdMatReq.RowCount;
                         if ((GrdMatReq.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdMatReq, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                            {
                                RowCount = GrdMatReq.RowCount;
                                GrdMatReq.Rows.Add();
                                GrdMatReq.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdMatReq.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                GrdMatReq.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                if (CmpReqType.Text != "")
                                {
                                    if (CmpReqType.Text == "ReturnToParty")
                                    {
                                        GrdMatReq.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_PartyReturnStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                    }
                                    else if (CmpReqType.Text == "Rework")
                                    {
                                        GrdMatReq.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_ReWorkStock", "PartCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                    }
                                    else if (CmpReqType.Text == "Scrap")
                                    {
                                        GrdMatReq.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_SumQtyTwo("Qty", "tbl_scrapstock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                    }
                                    else
                                    {
                                        GrdMatReq.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                    }
                                }
                                else
                                {
                                    GrdMatReq.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                }
                                //GrdMatReq.Rows[RowCount - 1].Cells[7].Value =SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmView.listvar,"LocationCode", TxtLocationCode.Text);
                                GrdMatReq.Rows[RowCount - 1].Cells[4].Selected = true;
                                GrdMatReq.CurrentCell = GrdMatReq.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("This Item Code Is Already Exist", SW.strCompanyName);
                            }
                        }
                         else if (SW.SWGridCheckReaptedTwo(GrdMatReq, FrmView.listvar, FrmView.ListSubVar, 2, 3))
                        {
                            GrdMatReq.CurrentRow.Cells[2].Value = FrmView.listvar;
                            GrdMatReq.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                            GrdMatReq.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                            if (CmpReqType.Text != "")
                            {
                                if (CmpReqType.Text == "ReturnToParty")
                                {
                                    GrdMatReq.CurrentRow.Cells[7].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_PartyReturnStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                }
                                else if (CmpReqType.Text == "Rework")
                                {
                                    GrdMatReq.CurrentRow.Cells[7].Value = SW.SWGet_SumQtyTwo("Qty", "Tbl_ReWorkStock", "PartCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                }
                                else if (CmpReqType.Text == "Scrap")
                                {
                                    GrdMatReq.CurrentRow.Cells[7].Value = SW.SWGet_SumQtyTwo("Qty", "tbl_scrapstock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                }
                                else
                                {
                                    GrdMatReq.CurrentRow.Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                                }
                            }
                            else
                            {
                                GrdMatReq.CurrentRow.Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                            }
                            //GrdMatReq.CurrentRow.Cells[7].Value = SW.SWGet_SumQtyTwo("Quantity", "Tbl_ItemStock", "ItemCode", FrmView.listvar, "LocationCode", TxtLocationCode.Text);
                            GrdMatReq.CurrentRow.Cells[4].Selected = true;
                            GrdMatReq.CurrentCell = GrdMatReq.CurrentRow.Cells[4];
                        }
                        else
                        {
                            MessageBox.Show("This Item Code Is Already Exist",SW.strCompanyName);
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

        public void DisplayHeaderTable(String FlagType, String RequestNo)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet ds = new DataSet();
                ds = BL.SelectGenMatReqDS(FlagType, RequestNo);
                if (ds.Tables[0].Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= ds.Tables[0].Rows.Count - 1)
                    {
                        if (Convert.ToString(ds.Tables[0].Rows[i]["RequestDate"]) == "")
                        {
                            TxtReqDate.Text = "";
                        }
                        else
                        {
                            TxtReqDate.Text = Convert.ToDateTime(ds.Tables[0].Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtAccYear.Text = ds.Tables[0].Rows[i]["AccYear"].ToString();
                        TxtReqBy.Text = ds.Tables[0].Rows[i]["RequestedBy"].ToString();
                        TxtAppBy.Text = ds.Tables[0].Rows[i]["ApprovedBy"].ToString();
                        TxtRemarks.Text = ds.Tables[0].Rows[i]["Remarks"].ToString();
                        TxtLocationCode.Text = ds.Tables[0].Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                        TxtDepCode.Text = ds.Tables[0].Rows[i]["DepartmentCode"].ToString();
                        TxtDepName.Text = SW.SWGetTblFld("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepCode.Text, "", "", "", "");
                        CmbType.Text = ds.Tables[0].Rows[i]["ReqType"].ToString();
                        CmpReqType.Text = ds.Tables[0].Rows[i]["StockType"].ToString();
                        i++;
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
       
        public void DisplayDtTable(String FlagType, String RequestNo)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet ds = new DataSet();
                ds = BL.SelectGenMatReqDS(FlagType, RequestNo);
                if (ds.Tables[0].Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= ds.Tables[0].Rows.Count - 1)
                    {
                        GrdMatReq.Rows.Add();
                        
                        GrdMatReq.Rows[i].Cells[2].Value = ds.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdMatReq.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", ds.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        if (Convert.ToString(GrdMatReq.Rows[i].Cells[3].Value) == "")
                        {
                            GrdMatReq.Rows[i].Cells[3].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", ds.Tables[0].Rows[i]["ItemCode"].ToString().Substring(0, 12), "", "", "", "");
                        }
                        GrdMatReq.Rows[i].Cells[4].Value = ds.Tables[0].Rows[i]["Quantity"].ToString();
                        GrdMatReq.Rows[i].Cells[5].Value = ds.Tables[0].Rows[i]["UOM"].ToString();
                        GrdMatReq.Rows[i].Cells[6].Value = ds.Tables[0].Rows[i]["RequestedFor"].ToString();
                        GrdMatReq.Rows[i].Cells[7].Value = ds.Tables[0].Rows[i]["StockInHand"].ToString();
                        GrdMatReq.Rows[i].Cells[8].Value = ds.Tables[0].Rows[i]["Remarks"].ToString();
                        i++;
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
       
        private void FrmGenMatReq_Load(object sender, EventArgs e)
        {
            try
            {                
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdMatReq);
                SW.SWRowHeaderNo(GrdMatReq);
                SW.SetFunctionalrights("Production", "General Request");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                //FillGrid();
                TxtReqBy.Text = MdlAuto.StrUserName;
                CmbType.Text = "General";
                SW1.DatePickerValidation(DTP1);
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void FrmGenMatReq_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtReqNo_KeyPress(object sender, KeyPressEventArgs e)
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
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtReqDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                }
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
        
        private void TxtReqBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }    
        }
       
        private void TxtReqBy_Enter(object sender, EventArgs e)
        {
            try
            {
                //label2.Visible = true;  
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReqBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int KeyDown = (int)Keys.F1;
                if ((int)e.KeyCode == KeyDown)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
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

        private void TxtReqBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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
       
        private void TxtReqBy_Leave(object sender, EventArgs e)
        {
            try
            {
                //label2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //Callsearch("Employee1");
                //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                //FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void TxtAppBy_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(TxtAppBy, label2, 1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtAppBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int KeyDown = (int)Keys.F1;
                //if ((int)e.KeyCode == KeyDown)
                //{
                //    Callsearch("Employee1");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                //    FrmV.Show(this);
                //}
                //else
                //{
                //    e.SuppressKeyPress = false;
                //    e.Handled = true;
                //}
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
                //if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                //{
                //    Callsearch("Employee1");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                //    FrmV.Show(this);
                //    e.Handled = true;
                //}
                //e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtAppBy_Leave(object sender, EventArgs e)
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
        
        private void GrdMatReq_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatReq.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                    FrmV.Show(this);
                }

                else if (GrdMatReq.CurrentCell.ColumnIndex == 2)
                {
                    if (CmbType.Text == "Quality")
                    {
                        if (CmpReqType.Text != "")
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                Callsearch("Material");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please select the Location", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please select the Location", SW.strCompanyName);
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
     
        private void GrdMatReq_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               if (GrdMatReq.CurrentCell.ColumnIndex == 2)
                {
                    LblHelp3.Visible = true;
                }
                if (GrdMatReq.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                //if (Convert.ToString(GrdMatReq.CurrentRow.Cells[2].Value) == "" || Convert.ToString(GrdMatReq.CurrentRow.Cells[3].Value) == "")
                //{
                //    if (BtnSubmit.Text == "&Submit")
                //    {
                //        GrdMatReq.CurrentRow.Cells[4].ReadOnly = false;
                //    }
                //}
                //else
                //{
                //    GrdMatReq.CurrentRow.Cells[4].ReadOnly = true;
                   
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdMatReq_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdMatReq.CurrentCell.ColumnIndex == 2)
                {
                    LblHelp3.Visible = false;
                }

                if (GrdMatReq.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void GrdMatReq_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdMatReq,2,13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdMatReq.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                        FrmV.Show(this);
                    }

                    else if (GrdMatReq.CurrentCell.ColumnIndex == 2)
                    {
                        if (CmbType.Text == "Quality")
                        {
                            if (CmpReqType.Text != "")
                            {
                                if (TxtLocationCode.Text != "")
                                {
                                    Callsearch("Material");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Location", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                Callsearch("Material");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please select the Location", SW.strCompanyName);
                            }
                        }
                    }
                    //else if (GrdMatReq.CurrentCell.ColumnIndex == 2)
                    //{
                    //    Callsearch("Material");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                    //    FrmV.Show(this);
                    //}
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdMatReq);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdMatReq.Rows.Insert(GrdMatReq.CurrentRow.Index, DataGrid);
                }  
                SW.SWRowHeaderNo(GrdMatReq);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReqDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                //    int keyascii = 0;
                //    keyascii = Convert.ToInt32(e.KeyChar);
                //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //    {
                //        if (SW.SWDateChar(keyascii) != 0)
                //        {
                //            e.Handled = true;
                //            SW.SWDate(keyascii, TxtReqDate);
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


                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtReqNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtReqNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_GenMatReqHd", "RequestNo", TxtReqNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtReqNo.Text = "";
                            TxtReqNo.Focus();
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

        private void DisplayStockQty()
        {
            try
            {
                String MatCode, StrSql;
                Double StkQty;
                StkQty = 0;
                for (int i = 0; i <= GrdMatReq.RowCount - 1; i++)
                {
                    con = SW.SwotConnection();
                    DataSet DS = new DataSet();
                    MatCode = Convert.ToString(GrdMatReq.Rows[i].Cells[2].Value);
                    StrSql = "Select Sum(Quantity) as Quantity from Tbl_ItemStock where  ItemCode='" + MatCode + "' and round(Quantity,0)>=1";
                    SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                    SDA.Fill(DS, "Tbl_ItemStock");
                    int row = DS.Tables[0].Rows.Count;
                    int a = 0;
                    while (a < row)
                    {
                        if (DS.Tables[0].Rows[a]["Quantity"] == DBNull.Value)
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(DS.Tables[0].Rows[a]["Quantity"].ToString());
                        }
                        a++;
                    }
                   GrdMatReq.Rows[i].Cells[7].Value = StkQty.ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReqDate_Enter(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtReqDate_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lbldate.Visible = false;
                    if (TxtReqDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtReqDate.Text);
                        TxtReqDate.Clear();
                    }
                    else
                    {
                        if (SW1.ValidateLeafYear(TxtReqDate) == false)
                        {
                            if (SW.SWValidateDate(Convert.ToDateTime(TxtReqDate.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                MessageBox.Show("Request Date Should be Within the Accounting Year", SW.strCompanyName);
                                TxtReqDate.Clear();
                            }
                        }
                        else
                        {
                            MessageBox.Show("Invalid date");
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

        private void GrdMatReq_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdMatReq);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmGenMatReq_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Production", "General Request");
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

        private void FillGrid()
        {
            try
            {
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SelectGenMatReqDS("FillGrid", MdlAuto.StrAccYear);
                int row = DS.Tables[0].Rows.Count;
                //GrdType.Rows.Clear();
                if (row > 0)
                {
                    GrdType.DataSource = DS.Tables[0];
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DS.Tables[0];
                    GrdType.Refresh();
                }
                /* int i = 0;
                 while (i < row)
                 {
                   
                     GrdType.Rows.Add();
                     GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                     GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                     GrdType.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["DepartmentCode"].ToString();
                     GrdType.Rows[i].Cells[2].Value = SW.SWGetTblFld("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Convert.ToString(DS.Tables[0].Rows[i]["DepartmentCode"]), "", "", "", "");
                     GrdType.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RequestedBy"].ToString();
                     i += 1;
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
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SelectGenMatReqDS("FillGrid1", MdlAuto.StrAccYear);
                int row = DS.Tables[0].Rows.Count;
                //GrdType.Rows.Clear();
                if (row > 0)
                {
                    GrdType.DataSource = DS.Tables[0];
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DS.Tables[0];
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
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SelectGenMatReqDS("TextChanged", TxtSReq.Text);
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    GrdType.DataSource = DS.Tables[0];
                    SW.SWRowHeaderNo(GrdType);
                }
                /*GrdType.Rows.Clear();
                int i = 0;
                while (i < row)
                {
                    GrdType.DataSource = DS;
                    SW.SWRowHeaderNo(GrdType);
                   /* GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["RequestNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["DepartmentCode"].ToString();
                    GrdType.Rows[i].Cells[2].Value = SW.SWGetTblFld("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Convert.ToString(DS.Tables[0].Rows[i]["DepartmentCode"]), "", "", "", "");
                    GrdType.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RequestedBy"].ToString();

                    i += 1;
                }*/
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
                           SW.SetFunctionalrights("Production", "General Request");
                            //FrmGenMatReq_Activated("", e);
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            string sp = (Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                            TxtReqNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                            string[] no = sp.Split('/');
                            TxtReqNo.Text = no[0].Substring(no[0].Length - 8, 8);
                            TxtAccYear.Text = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                            DisplayDtTable("SelectDt", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                            DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                            TbCtrlGenMatReq.SelectedTab = Add;
                            GrdMatReq.Focus();
                            CmpReqType.Enabled = false;
                            CmbType.Enabled = false;
                            SW.SWFormButtonStatus(this, "Update");
                        
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {
                        SW.SetFunctionalrights("Production", "General Request");
                        //FrmGenMatReq_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        if (SW.ChkReverseData("This Requsition No", "Tbl_GenMatIssHd", "RequestNo", Convert.ToString(GrdType.CurrentRow.Cells[2].Value), "", "", "General Material Issue"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectGenMatReq("Delete", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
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

        private void FrmGenMatReq_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "GeneralIssue", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "GeneralIssue", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "General Request");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    GrdMatReq.Focus();
                    FillGrid();
                    CmbType.SelectedIndex = -1;
                    CmbType.Enabled = true;
                    CmpReqType.SelectedIndex = -1;
                    CmpReqType.Enabled = true;
                    CmbType.Text = "General";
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
                    //if (SW.ChkReverseData("This Requsition No", "Tbl_GenMatIssHd", "RequestNo", TxtLocationCode.Text + "" + TxtReqNo.Text + '/' + TxtAccYear.Text, "", "", "General Material Issue"))
                    //{
                    StrAction = "Update";
                    //}

                }


                if (TxtReqNo.Text == "")
                {
                    MessageBox.Show("Requsition No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtReqNo.Focus();
                }

                else
                {
                    if (SW.SWGridValidate(GrdMatReq))
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.ChkReverseData("This Requsition No", "Tbl_GenMatIssHd", "RequestNo", TxtLocationCode.Text + "" + TxtReqNo.Text + '/' + TxtAccYear.Text, "", "", "General Material Issue"))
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSReq.Clear();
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

        private void TxtSReq_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GeneralMatReq");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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
                label7.Visible = true;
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
                    Callsearch("GeneralMatReq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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
                    Callsearch("GeneralMatReq");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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
                label7.Visible = false;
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

        private void GrdMatReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdMatReq.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                        FrmV.Show(this);
                    }
                    else if (GrdMatReq.CurrentCell.ColumnIndex == 2)
                    {
                        if (CmbType.Text == "Quality")
                        {
                            if (CmpReqType.Text != "")
                            {
                                if (TxtLocationCode.Text != "")
                                {
                                    Callsearch("Material");
                                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                                    FrmV.Show(this);
                                }
                                else
                                {
                                    MessageBox.Show("Please select the Location", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please select the Stock Type", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (TxtLocationCode.Text != "")
                            {
                                Callsearch("Material");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please select the Location", SW.strCompanyName);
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
        private void TbCtrlGenMatReq_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlGenMatReq.SelectedTab.Text == "Edit")
                {
                    GrdMatReq.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("Production", "General Request");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtReqBy.Text = MdlAuto.StrUserName;
                    CmbType.Text = "General";

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdMatReq.Rows.Clear();
                        SW.SWCntrlsClear(this);                   
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtReqBy.Text = MdlAuto.StrUserName;
                        CmbType.Enabled = true;
                        CmbType.Text = "General";
                        CmpReqType.SelectedIndex = -1;
                        CmpReqType.Enabled = true;
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                    }
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    CmbType.Enabled = true;
                    CmpReqType.Enabled = true;
                }
                else
                {
                    CmbType.Enabled = false;
                    CmpReqType.Enabled = false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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
            try
            {
                LblHp.Visible = true;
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                        FrmV.Show(this);
                        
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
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

        private void TxtDepName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                    FrmV.Show(this);
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtDepName_Enter(object sender, EventArgs e)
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

        private void TxtDepName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
                        FrmV.Show(this);
                       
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

        private void TxtDepName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GeneralMatReq");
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

        private void TxtDepName_Leave(object sender, EventArgs e)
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

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "General")
            {
                CmpReqType.SelectedIndex = -1;
                CmpReqType.Enabled = false;

            }
            else
            {
                CmpReqType.Enabled = true;
            }

        }

        private void GrdMatReq_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
        
        }

        private void CmpReqType_SelectedIndexChanged(object sender, EventArgs e)
        {
            
            //GrdMatReq.Rows.Clear();
        }

        private void CmpReqType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmpReqType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

    }
}