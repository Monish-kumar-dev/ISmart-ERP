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
    public partial class FrmShearing : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();      
        String StrAction, StrPass,ErrorResult;
        int _intInc_No;
        String RMPart = "";
        DataTable DT = new DataTable();      
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow1;
        DataRow DRow2;

        SqlConnection con;
        SqlDataAdapter SDA;
        SqlCommand cmd;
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

        public FrmShearing()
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
                    //TxtUnit.Text = MdlAuto.StrLoginUnit;
                    _intInc_No = SW.SWGetMaxCode("Tbl_ShearingHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    txtShearingNo.Text = Convert.ToString(string.Format("{0:D5}", _intInc_No));
                    TxtShearingDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txtAccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Request":
                        SW.SWComSearch("Select distinct a.ReqNo,a.ReqDt,b.ItemCode,d.ItemName,b.Qty,b.UOM from Tbl_MatReqHd a,Tbl_MatReqDt b,Tbl_ItemHd d where a.ReqNo=b.ReqNo and b.ItemCode=d.ItemCode and a.AccYear='" + MdlAuto.StrAccYear + "' and a.RequestType='Shearing Request' and a.LocationCode = '" + TxtLocationCode.Text + "' and A.ReqNo in (Select RequestNo from Tbl_MatIssHd)", "Requisition", "a.ReqNo", "a.ReqDt", this, "where", "Requisition No", "Requisition Date", "Desc", "b.ItemCode", "Item Code", "d.ItemName", "Item Name", "b.Qty", "Qty", "b.UOM", "UOM", "", "", "", 0, "");
                        break;

                    case "Item":
                        SW.SWComSearch("select distinct groupcode,groupname ,materialcode,MaterialName  from Tbl_Material", "Item", "Groupcode", "Groupname", this, "", "Group Code", "Group Name", "Desc", "MaterialCode", "Material Code", "Materialname", "Material Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "PartType":
                        SW.SWComSearch("select distinct Typecode,TypeName,Partno,partname from Tbl_Part ", "PartType", "Typecode", "TypeName", this, "", "Type Code", "Type Name", "Desc", "Partno", "Part No", "Partname", "Part Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Issue":
                        SW.SWComSearch("select Distinct IssueNo,IssueDate from shearingpnd ", "Issue", "IssueNo", "IssueDate", this, "", "Issue No", "Issue Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "IssueCode":
                        SW.SWComSearch("select distinct groupcode,groupname ,materialcode,MaterialName  from Tbl_Material ", "IssueCode", "Groupcode", "Groupname", this, "", "Group Code", "Group Name", "Desc", "MaterialCode", "Material Code", "Materialname", "Material Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Groupcode":
                        SW.SWComSearch("select distinct groupcode,groupname ,materialcode,MaterialName  from Tbl_Material ", "Groupcode", "Groupcode", "Groupname", this, "", "Group Code", "Group Name", "Desc", "MaterialCode", "Material Code", "Materialname", "Material Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MatCode":
                        SW.SWComSearch("select DCNo,DCDate,SubContractorCode,SubContractorName from Tbl_SubcontractorRMHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "SCDc", "DCNo", "DCDate", this, "where", "DC No", "DC Date", "Desc", "SubContractorCode", "SubContractor Code", "SubContractorName", "SubContractor Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SubContractor":
                        SW.SWComSearch("select distinct SubContractCode,SubContractName from Tbl_SubOpMap", "SubContractor", "SubContractCode", "SubContractName", this, "", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct ScCode,ScName from Tbl_ScPoHd", "SubContractor", "ScCode", "ScName", this, "", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RmStock":
                        //SW.SWComSearch("select distinct GroupCode,MatCode,MatName,Quantity from ViwRAMaterial where GroupCode='RM'and SCCode='" + TxtSubContCode.Text + "'", "RmStock", " GroupCode", "MatCode", this, "Where", "Group Code", "Material Code", "", "MatName", "Material Name", "Quantity", "Qty", "", "", "", "", "", "", "", 0, "");
                        // SW.SWComSearch("select distinct GroupCode,MatCode,MatName,Quantity from SCRAMATERIAL where SubContractCode='" + TxtSubContCode.Text + "'", "RmStock", "GroupCode", "MatCode", this, "Where", "Group Code", "Material Code", "", "MatName", "Material Name", "Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        string sql = "select * from (select a.GroupCode,a.MaterialCode,a.MaterialName,sum(a.Quantity) as Quantity from Tbl_GrnMatStock a  where a.Quantity>0 and a.GroupCode in('RMP','RMT') group by a.GroupCode,a.MaterialCode,a.MaterialName) as a";
                        SW.SWComSearch(sql, "RmStock", "a.GroupCode", "a.MaterialCode", this, "", "Group Code", "Material Code", "", "a.MaterialName", "Material Name", "a.Quantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Shearing":
                        SW.SWComSearch("select ShearingNo,ShearingDate,RFRMNo,RFRMDate from Tbl_ShearingHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "Shearing", "ShearingNo", "ShearingDate", this, "where", "Shearing No", "Shearing Date", "Desc", "RFRMNo", "RFRM No", "RFRMDate", "RFRM Date", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Machine":
                        SW.SWComSearch("select MachineCode,MachineName from Tbl_Machine", "Machine", "MachineCode", "MachineName", this, "", "Machine No", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtIssueNo.Focus();
                        break;

                    case "Request":
                        TxtIssueNo.Text = FrmView.listvar;
                        TxtIssueDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        DataTable dt = new DataTable();
                        dt = BL.SelectShearingtoIssuePnd(FrmView.listvar, "", "Issue");

                        if (dt.Rows.Count > 0)
                        {
                            GrdShearing.Rows.Clear();

                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdShearing.Rows.Add();
                                //RowCount = GrdShearing.RowCount;
                                GrdShearing.Rows[i].Cells[4].Value = SW.SWGet_Name("TypeCode", "Tbl_Part", "PartNo", dt.Rows[i]["Partno"].ToString());
                                GrdShearing.Rows[i].Cells[5].Value = dt.Rows[i]["Partno"].ToString();
                                GrdShearing.Rows[i].Cells[6].Value = dt.Rows[i]["Partname"].ToString();
                                GrdShearing.Rows[i].Cells[7].Value = dt.Rows[i]["GroupCode"].ToString();
                                GrdShearing.Rows[i].Cells[8].Value = dt.Rows[i]["MatCode"].ToString();
                                GrdShearing.Rows[i].Cells[9].Value = SW.SWGet_Name("MaterialName", "Tbl_Material", "MaterialCode", dt.Rows[i]["MatCode"].ToString());
                                GrdShearing.Rows[i].Cells[10].Value = dt.Rows[i]["IssQtyNoofsheet"].ToString();
                                GrdShearing.Rows[i].Cells[11].Value = dt.Rows[i]["IssQtyKgs"].ToString();
                                GrdShearing.Rows[i].Cells[12].Value = dt.Rows[i]["UOM"].ToString();
                                GrdShearing.Rows[i].Cells[15].Value = SW.SWGetTblFld("BatchCode", "tbl_ShearingIssDt", "IssueNo", FrmView.listvar, "Partno", dt.Rows[i]["Partno"].ToString(), "MatCode", dt.Rows[i]["MatCode"].ToString());
                                GrdShearing.Rows[i].Cells[16].Value = dt.Rows[i]["OrderType"].ToString();
                                GrdShearing.Rows[i].Cells[13].Selected = true;
                                GrdShearing.CurrentCell = GrdShearing.Rows[i].Cells[13];
                            }
                        }

                        break;

                    case "Shearing":
                        TxtSShearingNo.Text = FrmView.listvar;
                        break;

                    case "RFRMNO":
                        TxtIssueNo.Text = FrmView.listvar;
                        TxtIssueDate.Text = FrmView.ListSubVar;
                        break;
                    
                    case "PartType":
                        int RowCount = GrdShearing.RowCount;
                        if ((GrdShearing.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdShearing, FrmView.listvar, FrmView.ListSubVar1, 4, 5))
                            {
                                RowCount = GrdShearing.RowCount;
                                GrdShearing.Rows.Add();
                                GrdShearing.Rows[RowCount - 1].Cells[4].Value = FrmView.listvar;
                                GrdShearing.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                                GrdShearing.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar2;
                                GrdShearing.Rows[RowCount - 1].Cells[7].Selected = true;
                                GrdShearing.CurrentCell = GrdShearing.Rows[RowCount - 1].Cells[7];
                            }
                            else
                            {
                                MessageBox.Show("Part Type & Part Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdShearing, FrmView.listvar, FrmView.ListSubVar1, 4, 5))
                            {
                                GrdShearing.CurrentRow.Cells[4].Value = FrmView.listvar;
                                GrdShearing.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                                GrdShearing.CurrentRow.Cells[6].Value = FrmView.ListSubVar2;
                                GrdShearing.CurrentRow.Cells[7].Selected = true;
                                GrdShearing.CurrentCell = GrdShearing.CurrentRow.Cells[7];
                            }
                            else
                            {
                                MessageBox.Show("Part Type & Part Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "IssueCode":
                        if (SW.SWGridCheckReaptedTwo(GrdShearing, FrmView.listvar, FrmView.ListSubVar1, 7, 8))
                        {
                            GrdShearing.CurrentRow.Cells[7].Value = FrmView.listvar;
                            GrdShearing.CurrentRow.Cells[8].Value = FrmView.ListSubVar1;
                            GrdShearing.CurrentRow.Cells[9].Value = FrmView.ListSubVar2;
                            GrdShearing.CurrentRow.Cells[11].Value = SW.SWGet_Name("Uom", "Tbl_Material", "Materialcode", FrmView.ListSubVar1);
                        }
                        else
                        {
                            MessageBox.Show("Issue Code & Material Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "Groupcode":
                        if (SW.SWGridCheckReaptedTwo(GrdShearRetItem, FrmView.listvar, FrmView.ListSubVar1, 0, 1))
                        {
                            GrdShearRetItem.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdShearRetItem.CurrentRow.Cells[1].Value = FrmView.ListSubVar1;
                            GrdShearRetItem.CurrentRow.Cells[2].Value = FrmView.ListSubVar2;
                            GrdShearRetItem.CurrentRow.Cells[4].Value = SW.SWGet_Name("Uom", "Tbl_Material", "Materialcode", FrmView.ListSubVar1);
                        }
                        else
                        {
                            MessageBox.Show("Retitem Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "Machine":
                        int RowCount1 = GrdShearing.RowCount;
                        if ((GrdShearing.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdShearing, FrmView.listvar, 0))
                            {
                                RowCount1 = GrdShearing.RowCount;
                                GrdShearing.Rows.Add();
                                GrdShearing.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                                GrdShearing.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdShearing.Rows[RowCount1 - 1].Cells[2].Selected = true;
                                GrdShearing.CurrentCell = GrdShearing.Rows[RowCount1 - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Machine Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdShearing, FrmView.listvar, 0))
                            {
                                GrdShearing.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdShearing.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdShearing.CurrentRow.Cells[2].Selected = true;
                                GrdShearing.CurrentCell = GrdShearing.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Machine Code Already Exists", SW.strCompanyName);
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

        public void DisplayDtTable(string ShearingNo, string FlagType)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SheeringSelectDS(ShearingNo, FlagType);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    GrdShearing.Rows.Clear();
                    for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                    {
                        GrdShearing.Rows.Add();
                        GrdShearing.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                        GrdShearing.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                        GrdShearing.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["StartTime"].ToString();
                        GrdShearing.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["EndTime"].ToString();
                        GrdShearing.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartType"].ToString();
                        GrdShearing.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                        GrdShearing.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                        GrdShearing.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["IssueCode"].ToString();
                        GrdShearing.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                        GrdShearing.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                        GrdShearing.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["IssueNoofSheet"].ToString();
                        GrdShearing.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["IssueQtyKgs"].ToString();
                        GrdShearing.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GrdShearing.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdShearing.Rows[i].Cells[15].Value = DS.Tables[0].Rows[i]["BatchCode"].ToString();
                        GrdShearing.Rows[i].Cells[16].Value = DS.Tables[0].Rows[i]["OrderType"].ToString();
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

        public void DisplayInnerTable(string ShearingNo,string FlagType)
        {
            try
            {
                DtData1 = BL.SheeringSelect(ShearingNo, FlagType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(string ShearingNo, string FlagType)
        {
            try
            {
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                DS = BL.SheeringSelectDS(ShearingNo, FlagType);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    for (int i = 0; i <= DS.Tables[0].Rows.Count - 1; i++)
                    {                       
                        //TxtUnit.Text = DS.Tables[0].Rows[i]["Unit"].ToString();
                        TxtIssueNo.Text = DS.Tables[0].Rows[i]["RFRMNo"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[i]["RFRMDate"]) == "")
                        {
                            TxtShearingDate.Text = "";
                        }
                        else
                        {
                            TxtShearingDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[i]["RFRMDate"]).ToString("dd/MM/yyyy"));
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

        private void InsertTable(string FlagType)
        {
            try
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = txtShearingNo.Text + "/" + txtAccyr.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ShearingNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("MachineCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("MachineName", typeof(String)));
                DtData.Columns.Add(new DataColumn("StartTime", typeof(String)));
                DtData.Columns.Add(new DataColumn("EndTime", typeof(String)));
                DtData.Columns.Add(new DataColumn("PartType", typeof(String)));
                DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
                DtData.Columns.Add(new DataColumn("IssueCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("MaterialName", typeof(String)));
                DtData.Columns.Add(new DataColumn("IssueNoofSheet", typeof(String)));
                DtData.Columns.Add(new DataColumn("IssueQtyKgs", typeof(String)));
                DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
                DtData.Columns.Add(new DataColumn("BatchCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("OrderType", typeof(String)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 0; i < GrdShearing.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ShearingNo"] = Convert.ToString(com);
                    DRow["MachineCode"] = Convert.ToString(GrdShearing.Rows[i].Cells[0].Value);
                    DRow["MachineName"] = Convert.ToString(GrdShearing.Rows[i].Cells[1].Value);
                    DRow["StartTime"] = Convert.ToString(GrdShearing.Rows[i].Cells[2].Value);
                    DRow["EndTime"] = Convert.ToString(GrdShearing.Rows[i].Cells[3].Value);
                    DRow["PartType"] = Convert.ToString(GrdShearing.Rows[i].Cells[4].Value);
                    DRow["PartCode"] = Convert.ToString(GrdShearing.Rows[i].Cells[5].Value);
                    DRow["PartName"] = Convert.ToString(GrdShearing.Rows[i].Cells[6].Value);
                    DRow["IssueCode"] = Convert.ToString(GrdShearing.Rows[i].Cells[7].Value);
                    DRow["MaterialCode"] = Convert.ToString(GrdShearing.Rows[i].Cells[8].Value);
                    DRow["MaterialName"] = Convert.ToString(GrdShearing.Rows[i].Cells[9].Value);
                    DRow["IssueNoofSheet"] = Convert.ToString(GrdShearing.Rows[i].Cells[10].Value);
                    DRow["IssueQtyKgs"] = Convert.ToString(GrdShearing.Rows[i].Cells[11].Value);
                    DRow["Uom"] = Convert.ToString(GrdShearing.Rows[i].Cells[12].Value);
                    DRow["Remarks"] = Convert.ToString(GrdShearing.Rows[i].Cells[14].Value);
                    DRow["BatchCode"] = Convert.ToString(GrdShearing.Rows[i].Cells[15].Value);
                    DRow["OrderType"] = Convert.ToString(GrdShearing.Rows[i].Cells[16].Value);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                DtAllocate1 = DtData1;

                DtInsert = BL.Shearing(com.ToString(), TxtShearingDate.Text, txtShearingNo.Text, txtAccyr.Text, TxtIssueNo.Text, TxtIssueDate.Text,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate, DtAllocate1, TxtLocationCode.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData1.Rows.Clear();
                    DtData.Rows.Clear();
                    GrdShearRetItem.Rows.Clear();
                    GrdShearing.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    GrdShearRetItem.Focus();
                    FillGrid();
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

        private void DeleteTable(String FlagType)
        {
            try
            {
                DataTable DtDelete = new DataTable();
                DtDelete = BL.SheeringSelect(txtShearingNo.Text + "/" + txtAccyr.Text, FlagType);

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

        private void txtDt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtShearingDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtReqNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (txtShearingNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_ShearingHd", "ShearingNo", txtShearingNo.Text + "/" + txtAccyr.Text) == false)
                        {
                            txtShearingNo.Text = "";
                            txtShearingNo.Focus();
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
                if (TxtShearingDate.Text.Length < 10)
                {
                    SW.IsDate(TxtShearingDate.Text);
                    TxtShearingDate.Clear();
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
                TxtShearingDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                for (int i = 0; i < GrdShearRetItem.RowCount; i++)
                {
                    Double InnReqQty = 0.00, StkInHand = 0.00;
                    InnReqQty = Convert.ToDouble(GrdShearRetItem.Rows[i].Cells[4].Value);
                    StkInHand = Convert.ToDouble(GrdShearRetItem.Rows[i].Cells[6].Value);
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
                LblInsert.Visible = false;
                LblDelete.Visible = false;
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
                LblDelete.Visible = false;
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
                if (GrdShearing.CurrentRow.Cells[0].Value != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdShearRetItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ShearingNo"].ToString() == TxtLocationCode.Text + txtShearingNo.Text + "/" + txtAccyr.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdShearing.CurrentRow.Cells[0].Value)))
                            {
                                GrdShearRetItem.Rows.Add();
                                GrdShearRetItem.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["RetItemCode"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["RetItemName"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Uom"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["Size"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Density"].ToString();
                                GrdShearRetItem.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Area"].ToString();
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


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string Shearingno = Convert.ToString(txtShearingNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Partno = Convert.ToString(GrdShearing.CurrentRow.Cells[5].Value);
                        string Matcode = Convert.ToString(GrdShearing.CurrentRow.Cells[8].Value);
                        if ((DtData1.Rows[j - 1]["Shearingno"].ToString() == Shearingno & DtData1.Rows[j - 1]["Partcode"].ToString() == Partno & DtData1.Rows[j - 1]["Materialcode"].ToString() == Matcode))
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

        private void InnerDataDelF2(DataTable DT1, String ItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtLocationCode.Text + txtShearingNo.Text + "/" + txtAccyr.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntGrnNo & (DtData1.Rows[j - 1][3].ToString() == ItemCode)))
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
                if (SW.SWGridValidate(GrdShearRetItem))
                {
                    InnerDataDel(DtData1);
                    int count = GrdShearRetItem.RowCount;
                    for (int i = 0; i < GrdShearRetItem.RowCount - 1; i++)
                    {
                        String com = txtShearingNo.Text + "/" + txtAccyr.Text;
                        DRow1 = DtData1.NewRow();
                        int Count = GrdShearing.CurrentCell.RowIndex + 1;
                        DRow1["ShearingNo"] = Convert.ToString(com);
                        DRow1["PartCode"] = Convert.ToString(GrdShearing.CurrentRow.Cells[5].Value);
                        DRow1["MaterialCode"] = Convert.ToString(GrdShearing.CurrentRow.Cells[8].Value);
                        DRow1["Groupcode"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[0].Value);
                        DRow1["Retitemcode"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[1].Value);
                        DRow1["Retitemname"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[2].Value);
                        DRow1["StripPerSheet"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[3].Value);
                        DRow1["KgsPerSheet"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[4].Value);
                        DRow1["UOM"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[5].Value);
                        DRow1["TotalWeightPerStrip"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[6].Value);
                        DRow1["Remarks"] = Convert.ToString(GrdShearRetItem.Rows[i].Cells[7].Value);
                        DRow1["SlNo"] = Convert.ToInt32(i + 1);
                      
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }
                    MainVisibleStatus("Enable");
                    GrdShearRetItem.Visible = false;
                    GrdShearing.Visible = true;
                    LblHelp1.Visible = false;
                    lbldate.Visible = false;
                    LblDelete.Visible = false;
                    LblDelete.Visible = false;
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
                GrdShearing.Visible = true;
                LblHelp1.Visible = false;
                lbldate.Visible = false;
                LblDelete.Visible = false;
                GrdShearRetItem.Rows.Clear();
                MainVisibleStatus("Enable");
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
                if (GrdShearing.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
                    FrmV.Show(this);
                }
                if (GrdShearing.CurrentCell.ColumnIndex == 4)
                {
                    Callsearch("PartType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
                    FrmV.Show(this);
                }
                else if (GrdShearing.CurrentCell.ColumnIndex == 7)
                {
                    Callsearch("IssueCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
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

        private void GrdReqItem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdShearRetItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdShearRetItem.CurrentRow.Cells[0].ReadOnly = true;
                }
              
                if (GrdShearRetItem.RowCount > 1)
                {
                    LblInnRowDel.Visible = true;
                }
                else
                {
                    LblInnRowDel.Visible = false;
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
                if (GrdShearRetItem.RowCount > 1)
                {
                    LblInnRowDel.Visible = true;
                }
                else
                {
                    LblInnRowDel.Visible = false;
                }            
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
                    SW.SWGridLastColRowGen(GrdShearRetItem, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdShearRetItem.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Groupcode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
                        FrmV.Show(this);
                    }

                    else if (GrdShearRetItem.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("IssueCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    String PartCode, PoNo, PlanNo;
                    PlanNo = Convert.ToString(GrdShearing.CurrentRow.Cells[1].Value);
                    PoNo = Convert.ToString(GrdShearing.CurrentRow.Cells[3].Value);
                    PartCode = Convert.ToString(GrdShearing.CurrentRow.Cells[5].Value);
                    InnerDataDelF2(DtData1, PartCode, PoNo, PlanNo);
                    SW.STRowDelete(GrdShearRetItem);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdShearRetItem.Rows.Insert(GrdShearRetItem.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdShearRetItem);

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
                SW.SWRowHeaderNo(GrdShearRetItem);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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

     

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSShearing.CurrentCell.ColumnIndex == 2)
                    {
                        FrmShearing_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtShearingNo.Text = sps[0];
                        txtAccyr.Text = sps[1];
                        DisplayDtTable(Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplayInnerTable(Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value), "SelectInnDt");
                        DisplayHeaderTable(Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value), "SelectHd");
                        tabControl1.SelectedTab = Add;
                        GrdShearRetItem.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSShearing.CurrentCell.ColumnIndex == 3)
                    {
                        FrmShearing_Activated("", e);
                        if (MdlAuto.StrDelete == "1")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string sp = (Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            txtShearingNo.Text = sps[0];
                            txtAccyr.Text = sps[1];
                            DisplayDtTable(Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value), "SelectDt");
                            DisplayInnerTable(Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value), "SelectInnDt");
                            DisplayHeaderTable(Convert.ToString(GrdSShearing.CurrentRow.Cells[0].Value), "SelectHd");
                            StrAction = "Delete";
                            ChangeRecord("Delete");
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
                }
                if (txtShearingNo.Text == "")
                {
                    MessageBox.Show("Requsition No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtShearingNo.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GrdShearing))
                    {
                        if (SW.ValidateForm(this))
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSShearingNo.Clear();
                FillGrid();
                TxtSShearingNo.Focus();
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
                GrdSShearing.Rows.Clear();
                con = SW.SwotConnection();
                DataSet ds = new DataSet();
                ds = BL.SheeringSelectDS("", "Fill");
                int row = ds.Tables[0].Rows.Count;
                GrdSShearing.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdSShearing.Rows.Add();
                    GrdSShearing.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["ShearingNo"].ToString();
                    GrdSShearing.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["ShearingDate"]).ToString("dd/MM/yyyy");
                }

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
                SW.SWRowHeaderNo(GrdSShearing);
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
                    GrdShearRetItem.Rows.Clear();
                    GrdShearing.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }

                if (StrAction == "Cancel")
                {
                    DtData1.Rows.Clear();
                    GrdShearRetItem.Rows.Clear();
                    GrdShearing.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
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

    

        private void GrdReqItem_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void FrmShearing_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWGridColor(GrdSShearing);
                SW.SWRowHeaderNo(GrdSShearing);
                SW.SWGridColor(GrdShearRetItem);
                SW.SWRowHeaderNo(GrdShearRetItem);
                SW.SWGridColor(GrdShearing);
                SW.SWRowHeaderNo(GrdShearing);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdShearing.Focus();


                DtData1.Columns.Add(new DataColumn("ShearingNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Groupcode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Retitemcode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Retitemname", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StripPerSheet", typeof(double)));
                DtData1.Columns.Add(new DataColumn("KgsPerSheet", typeof(double)));
                DtData1.Columns.Add(new DataColumn("TotalWeightPerStrip", typeof(double)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmShearing_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmShearing_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmShearing_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Shearing Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Shearing Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtRFRMNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Issue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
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

        private void TxtRFRMNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Issue");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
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

        private void TxtRFRMNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Issue");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRFRMNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(Lbls3, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRFRMNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void GrdShearing_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdShearing, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    String ItemCode;
                    ItemCode = Convert.ToString(GrdShearing.CurrentRow.Cells[0].Value);
                    InnerDataDelF2(DtData1, ItemCode);
                    SW.STRowDelete(GrdShearing);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdShearing.Rows.Insert(GrdShearing.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdShearing);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdShearing_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdShearing.CurrentCell.ColumnIndex == 13 && (TxtIssueNo.Text != ""))
                {
                    GrdShearing.Visible = false;
                    GB4.Visible = true;
                    GrdShearRetItem.Visible = true;
                    TxtinnMaterialCode.Text = Convert.ToString(GrdShearing.CurrentRow.Cells[0].Value);                    
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                    MainVisibleStatus("Disable");
                }
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdShearing_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdShearing.RowCount > 1)
                {
                    LblDelete.Visible = true;
                }
                else
                {
                    LblDelete.Visible = false;
                }
                LblInsert.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdShearing_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdShearing.RowCount > 1)
                {
                    LblDelete.Visible = true;
                }
                else
                {
                    LblDelete.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSShearingNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Shearing");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSShearingNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Shearing");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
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

        private void TxtSShearingNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Shearing");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Shearing");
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

        private void TxtSShearingNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdSShearing.Rows.Clear();
                con = SW.SwotConnection();
                DataSet ds = new DataSet();
                ds = BL.SheeringSelectDS(TxtSShearingNo.Text, "SelectHd");
                int row = ds.Tables[0].Rows.Count;
                GrdSShearing.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GrdSShearing.Rows.Add();
                    GrdSShearing.Rows[i].Cells[0].Value = ds.Tables[0].Rows[i]["ShearingNo"].ToString();
                    GrdSShearing.Rows[i].Cells[1].Value = Convert.ToDateTime(ds.Tables[0].Rows[i]["ShearingDate"]).ToString("dd/MM/yyyy");
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSShearingNo_Enter(object sender, EventArgs e)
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

        private void TxtSShearingNo_Leave(object sender, EventArgs e)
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

        private void BtnCan_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdShearRetItem.Rows.Clear();
                    GrdShearing.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    GrdShearing.Focus();
                    FillGrid();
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

        private void GrdShearing_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdShearing);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdShearing_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdShearing);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
