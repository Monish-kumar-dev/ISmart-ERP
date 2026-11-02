using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmRnDJobOrder : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        int Count = 0;
        DataTable dt = new DataTable();

        public FrmRnDJobOrder()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmRnDJobOrder_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWGridColor(GrdJobOrder);
            SW.SWGridColor(GrdSJobOrderEdit);
            SW.SWGridColor(GrdDepartment);
            SW.SetFunctionalrights("R & D", "Job Order");
            SW.SWRowHeaderNo(GrdJobOrder);
            SW.SWRowHeaderNo(GrdSJobOrderEdit);
            SW.SWRowHeaderNo(GrdDepartment);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FillGrid();
            FillDepartment();
            TxtLocationCode.Focus();
            TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
            TxtPreparedBy.Text = MdlAuto.StrUserName;
            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            CodeGen();
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtJobOrdDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtJobOrdDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtJobOrdDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCode("Tbl_RnDJobOrderHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtJobOrdNo.Text = "PS" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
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
                    case "RnDJobOrder":
                        SW.SWComSearch("select Distinct JobOrderNo,JobOrderDt from Tbl_RnDJobOrderHd", "RnDJobOrder", "JobOrderNo", "JobOrderDt", this, "", "Production Schedule No", "Production Schedule Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                         String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        if (TxtJobOrdNo.Text != "")
                        {
                            String query = "select distinct A.ItemCode,A.ItemName,A.SubGroup,B.SubGroupName,A.ReLevelQty,A.UOM from Tbl_ItemHd A,Tbl_ItemSubGroup B where A.MainGroup = 'FG' and A.SubGroup = B.SubGroupCode";
                            SW.SWComSearch(query, "Item", "A.ItemCode", "A.ItemName", this, "where", "Item Code", "Item Name", "Desc", "A.SubGroup", "SubGroup Code", "B.SubGroupName", "SubGroup Name", "A.ReLevelQty", "Quantity", "A.UOM", "UOM", "", "", "", 0, "");
                        }
                        break;
                    case "JCCalendar":
                        SW.SWComSearch("select distinct JcNo,FromDate,ToDate,NoOfDays from Tbl_JcCalendar", "JCCalendar", "JcNo", "FromDate", this, "", "JC No", "From Date", "Asc", "ToDate", "To Date", "NoOfDays", "No Of Days", "", "", "", "", "", "", "", 0, "");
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
                    case "RnDJobOrder":
                        TxtSJobOrdNo.Text = FrmView.listvar;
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
                        TxtJCNo.Focus();
                        break;

                    case "Item":
                        int RowCount = GrdJobOrder.RowCount;
                        if ((GrdJobOrder.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdJobOrder,FrmView.listvar,1))
                            {
                                RowCount = GrdJobOrder.RowCount;
                                GrdJobOrder.Rows.Add();
                                GrdJobOrder.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdJobOrder.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdJobOrder.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GrdJobOrder.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                GrdJobOrder.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar3;
                                GrdJobOrder.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar4;
                                GrdJobOrder.Rows[RowCount - 1].Cells[5].Selected = true;
                                GrdJobOrder.CurrentCell = GrdJobOrder.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("Item No Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdJobOrder, FrmView.listvar, 1))
                            {
                                GrdJobOrder.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdJobOrder.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdJobOrder.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                GrdJobOrder.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                GrdJobOrder.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                                GrdJobOrder.CurrentRow.Cells[6].Value = FrmView.ListSubVar4;
                                GrdJobOrder.CurrentRow.Cells[5].Selected = true;
                                GrdJobOrder.CurrentCell = GrdJobOrder.CurrentRow.Cells[5];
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
                DRow = DtData.NewRow();
                DRow["JobOrderNo"] = Convert.ToString(com);
                DRow["GrdJobOrderNo"] = Convert.ToString(TxtLocationCode.Text + GrdJobOrder.Rows[i].Cells[0].Value);
                DRow["ItemCode"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[1].Value);
                DRow["SubGroupCode"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[3].Value);
                DRow["Quantity"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[6].Value);
                DRow["TargetFromDate"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[7].Value);
                DRow["TargetToDate"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[8].Value);
                DRow["Line"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[9].Value);
                DRow["Remarks"] = Convert.ToString(GrdJobOrder.Rows[i].Cells[10].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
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

             int RevisionNo;
            if (ChkRev.Checked == true)
            {
                RevisionNo = 1;
            }
            else
            {
                RevisionNo = 0;
            }

            String IncCode = Convert.ToString(TxtJobOrdNo.Text).Substring(2);

            dt = BL.RnDJobOrder(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtJobOrdDate.Text, TxtRemarks.Text, TxtPreparedBy.Text,
            TxtAppBy.Text, TxtFormNo.Text, IncCode, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, DtAllocate1, txtJobOrdRev.Text, RevisionNo, txtRevDt.Text, TxtJCNo.Text, TxtJcFfrmDt.Text, TxtJCToDt.Text);
            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                GrdDepartment.Rows.Clear();
                GrdJobOrder.Rows.Clear();
                ChkRev.Visible = false;
                SW.SetFunctionalrights("R & D", "Job Order");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                FillGrid();
                FillDepartment();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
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
                    String GrdProdSchNo = SW.SWGet_Name("GrdJobOrderNo", "Tbl_JobOrderDt", "JobOrderNo", Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                    if (SW.ChkReverseData("This Production Schedule No", "Tbl_JobCard", "JobOrderNo", GrdProdSchNo, "", "", "Job Card"))
                    {
                        StrAction = "Update";
                    }
                    else
                    {
                        return;
                    }
                }
                if (TxtJobOrdNo.Text == "")
                {
                    MessageBox.Show("JobOrder No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtJobOrdNo.Focus();
                }
                else
                {
                    if (SW.SWGridValidate(GrdJobOrder))
                    {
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
                SW.SetFunctionalrights("R & D", "Job Order");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdDepartment.Rows.Clear();
                    GrdJobOrder.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    ChkRev.Visible = false;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    FillDepartment();
                    TxtLocationCode.Focus();
                    TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                dt = BL.RnDSelectJobOrder("", "FillDepartment", "", "", "");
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
            dt = BL.RnDSelectJobOrder(JobOrderNo, "DepartmentDt", "", "", "");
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

        public void DisplayHeaderTable(String JobOrderNo)
        {
            DataTable dt = new DataTable();
            dt = BL.RnDSelectJobOrder(JobOrderNo, "SelectHd", "", "", MdlAuto.StrAccYear);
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
                DataTable DTREv = BL.RnDSelectJobOrder(JobOrderNo, "RevNo", "", "", "");
                txtJobOrdRev.Text = DTREv.Rows[0][0].ToString();
                TxtJCNo.Text = dt.Rows[0]["JCNo"].ToString();
                TxtJcFfrmDt.Text = Convert.ToDateTime(dt.Rows[0]["JCFromDt"]).ToString("dd/MM/yyyy");
                TxtJCToDt.Text = Convert.ToDateTime(dt.Rows[0]["JCToDt"]).ToString("dd/MM/yyyy");
            }
        }

        public void DisplayDtTable(String JobOrderNo)
        {
            DataTable dt = new DataTable();
            dt = BL.RnDSelectJobOrder(JobOrderNo, "SelectDt", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdJobOrder.Rows.Add();
                    GrdJobOrder.Rows[i].Cells[0].Value = dt.Rows[i]["GrdJobOrderNo"].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.Length));
                    GrdJobOrder.Rows[i].Cells[1].Value = dt.Rows[i]["ItemCode"].ToString();
                    GrdJobOrder.Rows[i].Cells[2].Value = dt.Rows[i]["ItemName"].ToString();
                    GrdJobOrder.Rows[i].Cells[3].Value = dt.Rows[i]["SubGroupCode"].ToString();
                    GrdJobOrder.Rows[i].Cells[4].Value = dt.Rows[i]["SubGroupName"].ToString();
                    GrdJobOrder.Rows[i].Cells[5].Value = dt.Rows[i]["Quantity"].ToString();
                    GrdJobOrder.Rows[i].Cells[6].Value = dt.Rows[i]["UOM"].ToString();
                    if (Convert.ToString(dt.Rows[i]["TargetFromDate"]) == "")
                    {
                        GrdJobOrder.Rows[i].Cells[7].Value = "";
                    }
                    else
                    {
                        GrdJobOrder.Rows[i].Cells[7].Value = (Convert.ToDateTime(dt.Rows[i]["TargetFromDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[i]["TargetToDate"]) == "")
                    {
                        GrdJobOrder.Rows[i].Cells[8].Value = "";
                    }
                    else
                    {
                        GrdJobOrder.Rows[i].Cells[8].Value = (Convert.ToDateTime(dt.Rows[i]["TargetToDate"]).ToString("dd/MM/yyyy"));
                    }
                    GrdJobOrder.Rows[i].Cells[9].Value = dt.Rows[i]["Line"].ToString();
                    GrdJobOrder.Rows[i].Cells[10].Value = dt.Rows[i]["Remarks"].ToString();
                }
            }
        }

        private void GrdSJobOrderEdit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSJobOrderEdit.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("R & D", "Job Order");
                        //FrmRnDJobOrder_Activated("",e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[2].Value);
                        TxtLocationName.Text = Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[3].Value);
                        string sp = (Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtJobOrdNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYear.Text = sps[1].ToString();
                        DisplayHeaderTable(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                        DisplayDeptTable(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                        TbJobOrder.SelectedTab = Add;
                        ChkRev.Visible = true;
                        TxtJobOrdNo.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSJobOrderEdit.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("R & D", "Job Order");
                        //FrmRnDJobOrder_Activated("",e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        String GrdProdSchNo = SW.SWGet_Name("GrdJobOrderNo","Tbl_JobOrderDt","JobOrderNo",Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value));
                        if (SW.ChkReverseData("This Production Schedule No", "Tbl_JobCard", "JobOrderNo", GrdProdSchNo, "", "", "Job Card"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.RnDSelectJobOrder(Convert.ToString(GrdSJobOrderEdit.CurrentRow.Cells[0].Value), "Delete", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    TxtSJobOrdNo.Clear();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid();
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
            GrdSJobOrderEdit.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.RnDSelectJobOrder("", "FillGrid", "", "", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSJobOrderEdit.Rows.Add();
                    GrdSJobOrderEdit.Rows[i].Cells[0].Value = dt.Rows[i]["JobOrderNo"].ToString();
                    GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                    GrdSJobOrderEdit.Rows[i].Cells[2].Value = dt.Rows[i]["LocationCode"].ToString();
                    GrdSJobOrderEdit.Rows[i].Cells[3].Value = dt.Rows[i]["LocationName"].ToString();
                }
            }
        }

        private void TxtSJobOrdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RnDJobOrder");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                    Callsearch("RnDJobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                    Callsearch("RnDJobOrder");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                    GrdSJobOrderEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.RnDSelectJobOrder(TxtSJobOrdNo.Text, "SelectHd", "", "", MdlAuto.StrAccYear);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSJobOrderEdit.Rows.Add();
                            GrdSJobOrderEdit.Rows[i].Cells[0].Value = dt.Rows[i]["JobOrderNo"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                            GrdSJobOrderEdit.Rows[i].Cells[2].Value = dt.Rows[i]["LocationCode"].ToString();
                            GrdSJobOrderEdit.Rows[i].Cells[3].Value = dt.Rows[i]["LocationName"].ToString();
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

        private void TxtJobOrdDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtJobOrdDate);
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

        private void TxtJobOrdDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS3, lbldate1, 0);
                lbldate1.Visible = true;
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
                lbldate1.Visible = false;
                if (TxtJobOrdDate.Text.Length < 10)
                {
                    SW.IsDate(TxtJobOrdDate.Text);
                    TxtJobOrdDate.Clear();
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
                TxtJobOrdDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
                if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                {
                    LblHelp1.Visible = true;
                    GrdCodeGen();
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
                if (GrdJobOrder.CurrentCell.ColumnIndex == 9)
                {
                    if (Convert.ToDateTime(GrdJobOrder.CurrentRow.Cells[7].Value) != null && Convert.ToDateTime(GrdJobOrder.CurrentRow.Cells[8].Value) != null)
                    {
                        if (SW.EntryDtChk("Target To Date", Convert.ToDateTime(GrdJobOrder.CurrentRow.Cells[7].Value), Convert.ToDateTime(GrdJobOrder.CurrentRow.Cells[8].Value), "Target From Date") == false)
                        {
                            GrdJobOrder.CurrentRow.Cells[8].Value = "";
                            GrdJobOrder.CurrentRow.Cells[8].Selected = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Date Should not empty", SW.strCompanyName, MessageBoxButtons.OK);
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
                if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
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
                GrdCodeGen();
                int keyCode = (int)Keys.F1;
                
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdJobOrder, 1, 13);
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
                if (GrdJobOrder.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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
            try
            {
                Callsearch("InspBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(LblS4, LblHp, 0);
        }

        private void TxtPreparedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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

        private void TxtPreparedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreparedBy_Leave(object sender, EventArgs e)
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

        private void TxtAppBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("AppBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
                FrmV.Show(this);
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
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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

        private void TxtAppBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("AppBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
                    FrmV.Show(this);
                    e.Handled = true;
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
                    GrdJobOrder.Rows.Clear();
                    GrdDepartment.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    SW.SetFunctionalrights("R & D", "Job Order");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtFormNo.Text = "MAL/PLA/WOR/001-01.09.2013";
                    FillDepartment();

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
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FillDepartment();
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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
                TxtFrom.Clear();
                TxtTo.Clear();
                FillGrid();
                TxtSJobOrdNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDJobOrder_Activated(object sender, EventArgs e)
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

        private void FrmRnDJobOrder_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Job Order");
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

        private void FrmRnDJobOrder_KeyPress(object sender, KeyPressEventArgs e)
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
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSJobOrdNo.Text == "")
                            {
                                DT = BL.RnDSelectJobOrder("", "FromDt1", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                            }
                            else if (TxtSJobOrdNo.Text != "")
                            {
                                DT = BL.RnDSelectJobOrder(TxtSJobOrdNo.Text, "FromDt2", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                            }
                            GrdSJobOrderEdit.Rows.Clear();
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSJobOrderEdit.Rows.Add();
                                    GrdSJobOrderEdit.Rows[i].Cells[0].Value = DT.Rows[i]["JobOrderNo"].ToString();
                                    GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                                    GrdSJobOrderEdit.Rows[i].Cells[2].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GrdSJobOrderEdit.Rows[i].Cells[3].Value = DT.Rows[i]["LocationName"].ToString();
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
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (TxtFrom.Text.Length == 10)
                        {
                            if (TxtSJobOrdNo.Text == "")
                            {
                                DT = BL.RnDSelectJobOrder("", "FromDt1", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                            }
                            else if (TxtSJobOrdNo.Text != "")
                            {
                                DT = BL.RnDSelectJobOrder(TxtSJobOrdNo.Text, "FromDt2", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                            }
                            GrdSJobOrderEdit.Rows.Clear();
                            if (DT.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    GrdSJobOrderEdit.Rows.Add();
                                    GrdSJobOrderEdit.Rows[i].Cells[0].Value = DT.Rows[i]["JobOrderNo"].ToString();
                                    GrdSJobOrderEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["JobOrderDt"]).ToString("dd/MM/yyyy");
                                    GrdSJobOrderEdit.Rows[i].Cells[2].Value = DT.Rows[i]["LocationCode"].ToString();
                                    GrdSJobOrderEdit.Rows[i].Cells[3].Value = DT.Rows[i]["LocationName"].ToString();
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

                DTP1.Visible = true;
                txtRevDt.Visible = true;
                DataTable DtRevNo = new DataTable();
                DtRevNo = BL.RnDSelectJobOrder(Com.ToString(), "RevNo", "", "", "");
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
            }

            else
            {
                LblRevNo.Visible = false;
                txtJobOrdRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                DTP1.Visible = false;
                txtRevDt.Visible = false;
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
                SW.VisibleF1Hlp(label7, lbldate1, 0);
                lbldate1.Visible = true;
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
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtRevDt);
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

        private void txtRevDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate1.Visible = false;
                if (txtRevDt.Text.Length < 10)
                {
                    SW.IsDate(txtRevDt.Text);
                    txtRevDt.Clear();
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
                Callsearch("JCCalendar");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
                FrmV.Show(this);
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
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JCCalendar");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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

        private void TxtJCNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JCCalendar");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDJobOrder");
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

        private void TxtJCNo_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

    }
}
