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
    public partial class FrmOTEstimation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;
        int IncNo;
        int OTEstAllocBasedonDept = 0;
        public FrmOTEstimation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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
        public void ChangeRecord(String StrAction)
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
                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        CodeGen();
                    }
                    GrdTDSEstimation.Rows.Clear();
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

        private void InsertTable(string FlagType)
        {
            if (AlreadyExist() == false)
            {
                return;
            }
            if (StrAction == "Save")
            {
                CodeGen();
            }
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtTransNo.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
            DtData.Columns.Add(new DataColumn("EstimationHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdTDSEstimation.RowCount - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["TransactionNo"] = Convert.ToString(com);
                DRow["EmployeeCode"] = Convert.ToString(GrdTDSEstimation.Rows[i].Cells[0].Value);
                DRow["EmployeeName"] = Convert.ToString(GrdTDSEstimation.Rows[i].Cells[1].Value);
                DRow["ShiftCode"] = Convert.ToString(GrdTDSEstimation.Rows[i].Cells[2].Value);
                DRow["EstimationHrs"] = Convert.ToDateTime(GrdTDSEstimation.Rows[i].Cells[6].Value).ToString("HH:mm:ss");
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //int IncNo1;
            //IncNo1 = Convert.ToInt32(com.ToString().Substring(3, 3));

            dt = BL.OTEstimation(com.ToString(), TxtTDate.Text, TxtCostCenter.Text, TxtDepartmentCode.Text, TxtShiftCode.Text, TxtStart.Text, TxtEnd.Text, TxtTotal.Text, IncNo, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString("dd/MM/yyyy"), DtAllocate, FlagType);


            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "OT Estimation");
                StrAction = "Save";
                CodeGen();
                SW.SWFormButtonStatus(this, "Save");
                TxtTransNo.Focus();
                GrdTDSEstimation.Rows.Clear();
                TxtTDate.Enabled = true;
                dateTimePicker1.Enabled = true;
                TxtDepart.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_OTEstimationHd", "IncNo", "", "", "", "");
            TxtTransNo.Text = "OTE" + Convert.ToString(String.Format("{0:D3}", IncNo));
            String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
        }


        public void DisplayHeaderTable(String TransactionNo, String FlagType)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectOTEstimation(TransactionNo, "", "SelectHd");
            if (dt.Rows.Count > 0)
            {
                TxtTransNo.Text = dt.Rows[0]["TransactionNo"].ToString();
                TxtTDate.Text = Convert.ToDateTime(dt.Rows[0]["TransactionDate"]).ToString("dd/MM/yyyy");
                TxtCostCenter.Text = dt.Rows[0]["Zone"].ToString();
                TxtDepartmentCode.Text = dt.Rows[0]["Department"].ToString();
                TxtShiftCode.Text = dt.Rows[0]["Shift"].ToString();
                TxtDepart.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartmentCode.Text);
                TxtShift.Text = SW.SWGet_Name("ShiftName", "Tbl_Shift", "ShiftCode", TxtShiftCode.Text);
                TxtStart.Text = dt.Rows[0]["ShiftStartTime"].ToString();
                TxtEnd.Text = dt.Rows[0]["ShiftEndTime"].ToString();
                TxtTotal.Text = dt.Rows[0]["TotalHrs"].ToString();
            }
        }

        public void DisplayDtTable(String Type)
        {

            int CurrentRow = FlxSOTEstimation.Row;

            //string SCategoryName = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
            string SCategoryName = Convert.ToString(FlxSOTEstimation[FlxSOTEstimation.Row, 1]);
            DataTable dtdisp = new DataTable();
            dtdisp = BL.SelectOTEstimation(SCategoryName, "", "SelectDt");
            if (dtdisp.Rows.Count > 0)
            {
                GrdTDSEstimation.Rows.Clear();
                for (int i = 0; i < dtdisp.Rows.Count; i++)
                {
                    GrdTDSEstimation.Rows.Add();
                    GrdTDSEstimation.Rows[i].Cells[0].Value = dtdisp.Rows[i]["EmployeeCode"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[1].Value = dtdisp.Rows[i]["EmployeeName"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[2].Value = dtdisp.Rows[i]["ShiftCode"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[3].Value = dtdisp.Rows[i]["ShiftName"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[4].Value = Convert.ToDateTime(dtdisp.Rows[i]["StartTime"]).ToString("HH:mm");
                    GrdTDSEstimation.Rows[i].Cells[5].Value = Convert.ToDateTime(dtdisp.Rows[i]["EndTime"]).ToString("HH:mm");
                    GrdTDSEstimation.Rows[i].Cells[6].Value = dtdisp.Rows[i]["EstimationHrs"].ToString();
                }
            }

        }

        private void FillGrid(string type)
        {

            FlxSOTEstimation.Rows.Count = 1;
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            if (type == "CurrentMonth")
            {
                dtf = BL.SelectOTEstimation(MdlAuto.StrAccYear, "", "CurrentMonth");
            }
            else
            {
                dtf = BL.SelectOTEstimation(MdlAuto.StrAccYear, "", "Fill");
            }
            if (dtf.Rows.Count > 0)
            {
                for (int i = 0; i < dtf.Rows.Count; i++)
                {

                    FlxSOTEstimation.Rows.Add();

                    FlxSOTEstimation[i + 1, 1] = dtf.Rows[i]["TransactionNo"].ToString();
                    //FlxSOTEstimation[i + 1, 2] = dt.Rows[i]["TransactionNo"].ToString();
                    FlxSOTEstimation[i + 1, 2] = Convert.ToDateTime(dtf.Rows[i]["TransactionDate"]).ToString("dd/MM/yyyy");
                    FlxSOTEstimation[i + 1, 3] = dtf.Rows[i]["Department"].ToString();
                    FlxSOTEstimation[i + 1, 4] = dtf.Rows[i]["DepartmentName"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(FlxSOTEstimation);
            FlxSOTEstimation.ClearFilter(1);
            FlxSOTEstimation.ClearFilter(2);
            FlxSOTEstimation.ClearFilter(3);
        }


        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        FrmOTEstimation_Activated("", e);
                        SW.SetFunctionalrights("HR", "OT Estimation");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtTransNo.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        TxtTDate.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                        DisplayDtTable("SelectDt");
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        tbCntrlStax.SelectedTab = Add;
                        TxtTDate.Enabled = false;
                        dateTimePicker1.Enabled = false;
                        TxtDepart.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        FrmOTEstimation_Activated("", e);
                        SW.SetFunctionalrights("HR", "OT Estimation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Estimation", "Tbl_OTAllocation", "TDate", Convert.ToDateTime(GrdType.CurrentRow.Cells[1].Value).ToString("yyyy-MM-dd"), "", "", "OT Allocation"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectOTEstimation(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "Delete");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid("CurrentMonth");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "OT Estimation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdTDSEstimation.Rows.Clear();
                    CodeGen();
                    TxtTDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtTDate.Enabled = true;
                    dateTimePicker1.Enabled = true;
                    TxtDepart.Enabled = true;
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSTranNo.Clear();

                FillGrid("All");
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
                    case "Service":
                        SW.SWComSearch("Select TransactionNo,TransactionDate from Tbl_OTEstimationHd", "Service", "TransactionNo", "TransactionDate", this, "", "Transaction No", "Transaction Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Cost":
                        SW.SWComSearch("Select distinct CostCenter from Tbl_EmployeeMaster", "Cost", "CostCenter", "", this, "", "Cost Center", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Shift":
                        SW.SWComSearch("Select distinct ShiftCode,ShiftName,StartTime,EndTime from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "StartTime", "Start Time", "EndTime", "End Time", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Depart":
                        SW.SWComSearch("Select DepartmentName,DepartmentCode from Tbl_DepartmentMaster", "Depart", "DepartmentName", "DepartmentCode", this, "", "Department Name", "Department Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Employee":
                        string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));
                        if (RoundOtstr == "1")
                        {
                            string str = @";with Change as(
                                            select a.EmployeeCode,a.EmployeeName,a.ProcessDate,a.ShiftCode,b.StartTime,b.EndTime,b.ShiftName from
                                            (select ROW_NUMBER() over (partition by a.EmployeeCode,a.ProcessDate order by a.EntryDate desc) RowNo,
                                            a.ProcessDate,a.EmployeeCode,b.EmployeeName,a.ShiftCode
	                                        from Tbl_RotationalShiftTrans a inner join Tbl_EmployeeMaster b on
	                                        a.EmployeeCode=b.EmployeeCode and b.RotationalShift=0 and b.OT=1 and b.DepartmentCode='" + TxtDepartmentCode.Text + @"'
	                                        )a inner join Tbl_Shift b on a.ShiftCode=b.ShiftCode 
	                                        where a.RowNo=1 and a.ProcessDate=convert(datetime,'" + TxtTDate.Text + @"',103)) 
	
	                                        select EmployeeCode,EmployeeName,a.ShiftCode,a.ShiftName,a.StartTime,a.EndTime from
                                           (select EmployeeCode,a.EmployeeName,b.ShiftCode,b.ShiftName,convert(time,b.StartTime) StartTime,convert(time,b.EndTime) EndTime        
                                           from Tbl_EmployeeMaster a inner join Tbl_Shift b on a.ShiftCode=b.ShiftCode      
                                           where WorkingStatus='Active'  and a.RotationalShift=0 and a.OT=1 and a.DepartmentCode='" + TxtDepartmentCode.Text + @"' and not exists (select * from Change c 
                                           where a.EmployeeCode=c.EmployeeCode)      
                                           union     
                                           select EmployeeCode,EmployeeName,ShiftCode,ShiftName,convert(time,StartTime),convert(time,EndTime) from Change
                                           union       
                                           select a.EmployeeCode,a.EmployeeName,b.ShiftCode,c.ShiftName,convert(time,c.StartTime),convert(time,c.EndTime)       
                                           from Tbl_EmployeeMaster a inner join Tbl_RotationalShiftHD b on a.EmployeeCode=b.EmployeeCode      
                                           inner join Tbl_Shift c on b.ShiftCode=c.ShiftCode       
                                           where WorkingStatus='Active' and a.RotationalShift=1 and a.OT=1 and a.DepartmentCode='" + TxtDepartmentCode.Text + @"'
                                           and ProcessDate=convert(datetime,'" + TxtTDate.Text + @"',103))a";

//                            string str = @"select EmployeeCode,EmployeeName,a.ShiftCode,a.ShiftName,a.StartTime,a.EndTime from(
//                                          select EmployeeCode,EmployeeName,b.ShiftCode,b.ShiftName,convert(time,b.StartTime) StartTime,convert(time,b.EndTime) EndTime 
//                                           from Tbl_EmployeeMaster a inner join Tbl_Shift b on a.ShiftCode=b.ShiftCode 
//                                           where a.DepartmentCode='" + TxtDepartmentCode.Text + @"' and  WorkingStatus='Active' and a.RotationalShift=0 and a.OT=1  union  
//                                          select a.EmployeeCode,a.EmployeeName,c.ShiftCode,c.ShiftName,convert(time,c.StartTime),convert(time,c.EndTime)  from Tbl_EmployeeMaster a 
//                                           inner join Tbl_RotationalShiftHD b on a.EmployeeCode=b.EmployeeCode inner join Tbl_Shift c on b.ShiftCode=c.ShiftCode  
//                                           where a.DepartmentCode='" + TxtDepartmentCode.Text + @"' and WorkingStatus='Active' and a.RotationalShift=1 
//                                           and ProcessDate=convert(datetime,'" + TxtTDate.Text + "',103) and a.OT=1)a ";

                            SW.SWComSearch(str, "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "ShiftCode", "Shift Code", "ShiftName", "Shift Name", "StartTime", "Start Time", "EndTime", "End Time", "", "", "", 0, "");

                        }
                        else
                        {
                            string str = @";with Change as(select a.EmployeeCode,a.EmployeeName,a.ProcessDate,a.ShiftCode,b.StartTime,b.EndTime,b.ShiftName from
                                            (select ROW_NUMBER() over (partition by a.EmployeeCode,a.ProcessDate order by a.EntryDate desc) RowNo,
                                            a.ProcessDate,a.EmployeeCode,b.EmployeeName,a.ShiftCode
	                                        from Tbl_RotationalShiftTrans a inner join Tbl_EmployeeMaster b on
	                                        a.EmployeeCode=b.EmployeeCode and b.RotationalShift=0 and b.OT=1)a inner join Tbl_Shift b on a.ShiftCode=b.ShiftCode 
	                                        where a.RowNo=1 and a.ProcessDate=convert(datetime,'" + TxtTDate.Text + @"',103)) 
	
	                                        select EmployeeCode,EmployeeName,a.ShiftCode,a.ShiftName,a.StartTime,a.EndTime from
                                           (select EmployeeCode,a.EmployeeName,b.ShiftCode,b.ShiftName,convert(time,b.StartTime) StartTime,convert(time,b.EndTime) EndTime        
                                           from Tbl_EmployeeMaster a inner join Tbl_Shift b on a.ShiftCode=b.ShiftCode      
                                           where WorkingStatus='Active'  and a.RotationalShift=0 and a.OT=1 and not exists (select * from Change c 
                                           where a.EmployeeCode=c.EmployeeCode)      
                                           union     
                                           select EmployeeCode,EmployeeName,ShiftCode,ShiftName,convert(time,StartTime),convert(time,EndTime) from Change
                                           union       
                                           select a.EmployeeCode,a.EmployeeName,b.ShiftCode,c.ShiftName,convert(time,c.StartTime),convert(time,c.EndTime)       
                                           from Tbl_EmployeeMaster a inner join Tbl_RotationalShiftHD b on a.EmployeeCode=b.EmployeeCode      
                                           inner join Tbl_Shift c on b.ShiftCode=c.ShiftCode       
                                           where WorkingStatus='Active' and a.RotationalShift=1 and a.OT=1 and ProcessDate=convert(datetime,'" + TxtTDate.Text + @"',103))a";

                            SW.SWComSearch(str, "Employee", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "ShiftCode", "Shift Code", "ShiftName", "Shift Name", "StartTime", "Start Time", "EndTime", "End Time", "", "", "", 0, "");
                        }
                        break;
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Service":
                    TxtSTranNo.Text = FrmView.listvar;
                    break;

                case "Cost":
                    TxtCostCenter.Text = FrmView.listvar;

                    break;

                case "Depart":
                    TxtDepart.Text = FrmView.listvar;
                    TxtDepartmentCode.Text = FrmView.ListSubVar;
                    break;

                case "Shift":
                    TxtShiftCode.Text = FrmView.listvar;
                    TxtShift.Text = FrmView.ListSubVar;
                    TxtStart.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("HH:mm");
                    TxtEnd.Text = Convert.ToDateTime(FrmView.ListSubVar2).ToString("HH:mm");
                    break;

                case "Employee":
                    int RowCount = GrdTDSEstimation.RowCount;
                    if ((GrdTDSEstimation.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdTDSEstimation, FrmView.listvar, 0))
                        {
                            RowCount = GrdTDSEstimation.RowCount;
                            GrdTDSEstimation.Rows.Add();
                            GrdTDSEstimation.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdTDSEstimation.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdTDSEstimation.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdTDSEstimation.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdTDSEstimation.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                            GrdTDSEstimation.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar4;
                        }
                        else
                        {
                            MessageBox.Show("Employee Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdTDSEstimation, FrmView.listvar, 0))
                        {
                            GrdTDSEstimation.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdTDSEstimation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdTDSEstimation.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdTDSEstimation.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdTDSEstimation.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                            GrdTDSEstimation.CurrentRow.Cells[5].Value = FrmView.ListSubVar4;
                        }
                        else
                        {
                            MessageBox.Show("Employee Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }

        private void tbCntrlStax_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrlStax.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdType.Rows.Clear();
                    FillGrid("CurrentMonth");
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdTDSEstimation.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        //{
        //    {
        //        try
        //        {
        //            if (TxtSTranNo.Text != "")
        //            {
        //                //GrdSLoanSplitUp.Rows.Clear();
        //                FlxSOTEstimation.Rows.Count = 1;
        //                DataTable dt = new DataTable();
        //                dt = BL.SelectLoanSplitUp(TxtSTranNo.Text, "", "TextChanged");
        //                if (dt.Rows.Count > 0)
        //                {
        //                    for (int i = 0; i < dt.Rows.Count; i++)
        //                    {
        //                        FlxSOTEstimation.Rows.Add();
        //                        FlxSOTEstimation[i + 1, 0] = dt.Rows[i]["TransactionNo"].ToString();
        //                        FlxSOTEstimation[i + 1, 1] = dt.Rows[i]["TransactionDate"].ToString();
        //                    }
        //                }
        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //            System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //            BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //            MessageBox.Show(ex.Message.ToString());
        //        }
        //    }


        //}

        private void GrdCalculation()
        {
            //Double EstimationHrs = 0.00, TotalHrs = 0.00;
            //for (int i = 0; i < GrdTDSEstimation.RowCount - 1; i++)
            //{
            //    EstimationHrs = Convert.ToDouble(GrdTDSEstimation.Rows[i].Cells[2].Value);
            //    TotalHrs = TotalHrs + EstimationHrs;

            //}
            //TxtTotal.Text = TotalHrs.ToString();

        }

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Service");
                FrmView Frmv = new FrmView(this, "SerTaxAbtement");
                Frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Service");
                        FrmView Frmv = new FrmView(this, "Estimation");
                        Frmv.ShowDialog();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdTDSEstimation))
                    {
                        if (AlreadyExist() == false)
                        {
                            return;
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                        //CodeGen();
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Service");
                FrmView Frmv = new FrmView(this, "SerTaxAbtement");
                Frmv.ShowDialog();
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
                //CodeGennew();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
                {
                    e.Handled = true;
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

        private void TxtTransNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
                {
                    e.Handled = true;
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

        private void GrdService_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = true;
                if (GrdTDSEstimation.CurrentCell.ColumnIndex == 0)
                {
                    LblHp1.Visible = true;
                }
                if (GrdTDSEstimation.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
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

        private void TxtSTranNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenter_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Cost");
                FrmView Frmv = new FrmView(this, "Estimation");
                Frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenter_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenter_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenter_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Cost");
                        FrmView Frmv = new FrmView(this, "Estimation");
                        Frmv.ShowDialog();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Cost");
                FrmView Frmv = new FrmView(this, "Estimation");
                Frmv.ShowDialog();
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShift_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Shift");
                FrmView Frmv = new FrmView(this, "Estimation");
                Frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtShift_Enter(object sender, EventArgs e)
        {
            try
            {
                Lblhp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShift_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShift_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Shift");
                        FrmView Frmv = new FrmView(this, "Estimation");
                        Frmv.ShowDialog();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Shift");
                    FrmView Frmv = new FrmView(this, "Estimation");
                    Frmv.ShowDialog();
                    e.Handled = true;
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

        private void GrdTDSEstimation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdTDSEstimation.CurrentCell.ColumnIndex == 0)
                {
                     string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));

                     if (RoundOtstr == "0" || RoundOtstr == "")
                     {
                             Callsearch("Employee");
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                             FrmV.Show(this);
                       
                     }
                     else
                     {
                         if (TxtDepart.Text != "")
                         {
                             Callsearch("Employee");
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                             FrmV.Show(this);
                         }
                         else
                         {
                             MessageBox.Show("Department Should not be empty");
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

        private void GrdTDSEstimation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTDSEstimation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSEstimation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTDSEstimation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSEstimation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = true;
                if (GrdTDSEstimation.CurrentCell.ColumnIndex == 0)
                {
                    LblHp1.Visible = true;
                }
                if (GrdTDSEstimation.RowCount > 1)
                {
                    lblrow.Visible = true;
                }
                else
                {
                    lblrow.Visible = false;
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

        private void GrdTDSEstimation_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblRowInsert.Visible = false;
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSEstimation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdTDSEstimation, 0, 13);
                }

                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdTDSEstimation.CurrentCell.ColumnIndex == 0)
                    {
                          string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));

                          if (RoundOtstr == "0" || RoundOtstr == "")
                          {


                              Callsearch("Employee");
                              SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                              FrmV.Show(this);
                          }

                          else
                          {
                              if (TxtDepart.Text != "")
                              {
                                  Callsearch("Employee");
                                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                                  FrmV.Show(this);
                              }
                              else
                              {
                                  MessageBox.Show("Department Should not be empty");
                              }

                          }

                    }
                    //else if (GrdService.CurrentCell.ColumnIndex == 3)
                    //{
                    //    Callsearch("CurrencyMaster");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Cash");
                    //    FrmV.ShowDialog(this);
                    //}
                    //else
                    //{
                    //    e.SuppressKeyPress = false;
                    //}
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdTDSEstimation);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdTDSEstimation.Rows.Insert(GrdTDSEstimation.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdTDSEstimation);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepart_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Depart");
                FrmView Frmv = new FrmView(this, "Estimation");
                Frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepart_Enter(object sender, EventArgs e)
        {
            try
            {
                Lblhp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepart_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp2.Visible = false;
                if (AlreadyExist() == false)
                {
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

        private void TxtDepart_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Depart");
                        FrmView Frmv = new FrmView(this, "Estimation");
                        Frmv.ShowDialog();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDepart_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("Depart");
                FrmView Frmv = new FrmView(this, "Estimation");
                Frmv.ShowDialog();
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSEstimation_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                GrdCalculation();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOTEstimation_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWFormColor(this);
                SW.SWGridColor(GrdTDSEstimation);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdTDSEstimation);
                SW.SWRowHeaderNo(GrdType);
                SW.SetFunctionalrights("HR", "OT Estimation");
                StrAction = "Save";

                SW.SWFormButtonStatus(this, "Save");
                TxtTDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));
                if (RoundOtstr == "1")
                {
                    TxtDepart.Visible = true;
                    LblDepart.Visible = true;
                    label7.Visible = true;
                }
                else
                {
                    TxtDepart.Visible = false;
                    LblDepart.Visible = false;
                    label7.Visible = false;
                }
                if (RoundOtstr == "0" || RoundOtstr == "")
                {
                    //FillGrid1();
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
        private void FillGrid1()
        {
            GrdTDSEstimation.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectOTEstimation("", TxtTDate.Text, "Process");
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdTDSEstimation.Rows.Add();
                    GrdTDSEstimation.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["ShiftCode"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["ShiftName"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["StartTime"].ToString();
                    GrdTDSEstimation.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["EndTime"].ToString();
                    //GrdTDSEstimation.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
                }
            }
        }

        private void FrmOTEstimation_FormClosing(object sender, FormClosingEventArgs e)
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
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("HR", "OT Estimation");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOTEstimation_Activated(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDSEstimation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdTDSEstimation_CellMouseDoubleClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (GrdTDSEstimation.CurrentCell.ColumnIndex == 0)
            {
                  string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));

                  if (RoundOtstr == "0" || RoundOtstr == "")
                  {
                          Callsearch("Employee");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                          FrmV.Show(this);
                      
                  }
                  else
                  {
                      if (TxtDepart.Text != "")
                      {
                          Callsearch("Employee");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                          FrmV.Show(this);
                      }
                      else
                      {
                          MessageBox.Show("Department Should not be empty");
                      }
                  }

            }
        }

        private bool AlreadyExist()
        {
            bool Ex = true;
            if (TxtTDate.Text != "" && TxtDepart.Text != "" && StrAction == "Save")
            {
                string Exist = SW.SWGet_NameTwo("AccountYear", "Tbl_OTEstimationHd", "Department", TxtDepartmentCode.Text, "TransactionDate", Convert.ToDateTime(TxtTDate.Text).ToString("yyyy-MM-dd"));
                if (Convert.ToString(Exist) != "")
                {
                    MessageBox.Show("Already Process");
                    Ex = false;
                }
            }
            else if (TxtTDate.Text != "" && TxtDepart.Text == "" && StrAction == "Save")
            {
                string Exist = SW.SWGet_Name("AccountYear", "Tbl_OTEstimationHd", "TransactionDate", Convert.ToDateTime(TxtTDate.Text).ToString("yyyy-MM-dd"));
                if (Convert.ToString(Exist) != "")
                {
                    MessageBox.Show("Already Process");
                    Ex = false;
                }
            }
            return Ex;
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            if (AlreadyExist() == false)
            {
                return;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            FillGrid("CurrentMonth");
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void FlxSOTEstimation_MouseClick(object sender, MouseEventArgs e)
        {

            try
            {

                int CurrentRow = FlxSOTEstimation.Row;
                int CurrentRow1 = FlxSOTEstimation.MouseRow;
                if (CurrentRow >= 1 && CurrentRow1 > 0)
                {
                    if (Convert.ToString(FlxSOTEstimation[CurrentRow, 1]) != "")
                    {
                        if (FlxSOTEstimation.ColSel == 5)
                        {
                            FrmOTEstimation_Activated("", e);
                            SW.SetFunctionalrights("HR", "OT Estimation");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtTransNo.Text = Convert.ToString(FlxSOTEstimation[CurrentRow, 1]);
                            TxtTDate.Text = Convert.ToString(FlxSOTEstimation[CurrentRow, 2]);
                            //TxtTDate.Text = Convert.ToDateTime(FlxSOTEstimation[FlxSOTEstimation.Row, 1]).ToString("dd/MM/yyyy");
                            DisplayDtTable("SelectDt");

                            DisplayHeaderTable(Convert.ToString(FlxSOTEstimation[CurrentRow, 1]), "SelectHd");
                            tbCntrlStax.SelectedTab = Add;
                            TxtTDate.Enabled = false;
                            dateTimePicker1.Enabled = false;
                            TxtDepart.Enabled = false;
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (FlxSOTEstimation.ColSel == 6)
                        {
                            FrmOTEstimation_Activated("", e);
                            SW.SetFunctionalrights("HR", "OT Estimation");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            if (SW.ChkReverseData("This Estimation", "Tbl_OTAllocation", "TDate", Convert.ToDateTime(FlxSOTEstimation[CurrentRow, 2]).ToString("yyyy-MM-dd"), "", "", "OT Allocation"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();

                                    DeleteDtData = BL.SelectOTEstimation(Convert.ToString(FlxSOTEstimation[CurrentRow, 1]), "", "Delete");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    FillGrid("CurrentMonth");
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

        private void FlxSOTEstimation_TextChanged(object sender, EventArgs e)
        {
            // {
            //    try
            //    {
            //        if (TxtSTranNo.Text != "")
            //        {
            //            //GrdSLoanSplitUp.Rows.Clear();
            //            FlxSOTEstimation.Rows.Count =1;
            //            DataTable dt = new DataTable();
            //            dt = BL.SelectOTEstimation(TxtSTranNo.Text, "", "TextChanged");
            //            if (dt.Rows.Count > 0)
            //            {
            //                for (int i = 0; i < dt.Rows.Count; i++)
            //                {
            //                    FlxSOTEstimation.Rows.Add();
            //                    FlxSOTEstimation[i + 1, 1] = dt.Rows[i]["TransactionNo"].ToString();
            //                    FlxSOTEstimation[i + 1, 3] = dt.Rows[i]["TransactionDate"].ToString();
            //                }
            //            }
            //        }
            //    }
            //    catch (Exception ex)
            //    {
            //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}

            // }


        }

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTranNo.Text != "")
                {
                    //GrdSLoanSplitUp.Rows.Clear();
                    FlxSOTEstimation.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectOTEstimation(TxtSTranNo.Text, "", "TextChanged");

                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxSOTEstimation.Rows.Add();
                            FlxSOTEstimation[i + 1, 1] = dt.Rows[i]["TransactionNo"].ToString();
                            FlxSOTEstimation[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["TransactionNoDate"]).ToString("dd/MM/yyyy");
                            // FlxSOTAllocation[i + 1, 1] = Convert.ToDateTime(dt.Rows[i]["TDate"]).ToString("dd/MM/yyyy");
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

        private void TxtTDate_TextChanged(object sender, EventArgs e)
        {
            //string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));
            //if (RoundOtstr == "0" || RoundOtstr == "")
            //{

            //    GrdTDSEstimation.Rows.Clear();
            //    DataTable SelectDtData = new DataTable();
            //    SelectDtData = BL.SelectOTEstimation("", TxtTDate.Text, "Process");
            //    if (SelectDtData.Rows.Count > 0)
            //    {
            //        for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //        {
            //            GrdTDSEstimation.Rows.Add();
            //            GrdTDSEstimation.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmployeeCode"].ToString();
            //            GrdTDSEstimation.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"].ToString();
            //            GrdTDSEstimation.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["ShiftCode"].ToString();
            //            GrdTDSEstimation.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["ShiftName"].ToString();
            //            GrdTDSEstimation.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["StartTime"].ToString();
            //            GrdTDSEstimation.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["EndTime"].ToString();
            //            //GrdTDSEstimation.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["DivisionName"].ToString();
            //        }
            //    }
            //}
        }

        private void GrdTDSEstimation_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
          
        }

        private void GrdTDSEstimation_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdTDSEstimation.CurrentCell.ColumnIndex == 0)
            {
                string RoundOtstr = Convert.ToString(SW.SWGet_Name("OTEstAllocBasedonDept", "RuleEngineHd", "OTEstAllocBasedonDept", "1"));

                if (RoundOtstr == "0" || RoundOtstr == "")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                    FrmV.Show(this);

                }
                else
                {
                    if (TxtDepart.Text != "")
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Estimation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Department Should not be empty");
                    }
                }

            }
        }

        private void TxtTDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTDate);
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

    }
}
