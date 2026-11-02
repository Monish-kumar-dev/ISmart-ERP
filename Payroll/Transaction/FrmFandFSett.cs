using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmFandFSett : Form
    {
        public FrmFandFSett()
        {
            InitializeComponent();
        }
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
 

        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction, StrErrorResult;


        private void FrmFandFSett_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("HR", "Final Settlement");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CodeGen();
            FillGrid();
            FlexGridRows();
        }

        public void FlexGridRows()
        {
            c1FlexGrid1Earn.Rows.Count = 15;
            c1FlexGridDeduct.Rows.Count = 8;
            c1FlexGridDeduct[0, 1] = "Description";
            c1FlexGridDeduct[0, 2] = "Amount";
            c1FlexGrid1Earn[0, 1] = "Description";
            c1FlexGrid1Earn[0, 2] = "Amount";
            c1FlexGrid1Earn[1, 1] = "Basic";
            c1FlexGrid1Earn[2, 1] = "HRA";
            c1FlexGrid1Earn[3, 1] = "DA";
            c1FlexGrid1Earn[4, 1] = "Conveyance";
            c1FlexGrid1Earn[5, 1] = "Additional Pay";
            c1FlexGrid1Earn[6, 1] = "OT";
            c1FlexGrid1Earn[7, 1] = "Mobile Allowance";
            c1FlexGrid1Earn[8, 1] = "Batta";
            c1FlexGrid1Earn[9, 1] = "Medical Reimbursement - Taxable";
            c1FlexGrid1Earn[10, 1] = "Medical Reimbursement - Non Taxable";
            c1FlexGrid1Earn[11, 1] = "LTA Reimbursement";
            c1FlexGrid1Earn[12, 1] = "Variable Performance Pay (VPP)";
            c1FlexGrid1Earn[13, 1] = "Bonus";
            c1FlexGrid1Earn[14, 1] = "Gratuity";
            c1FlexGridDeduct[1, 1] = "PF";
            c1FlexGridDeduct[2, 1] = "ESI";
            c1FlexGridDeduct[3, 1] = "PT";
            c1FlexGridDeduct[4, 1] = "TDS";
            c1FlexGridDeduct[5, 1] = "LWF";
            c1FlexGridDeduct[6, 1] = "Loan/Advance";
            c1FlexGridDeduct[7, 1] = "Mobile Deduction";

            c1FlexGrid1Earn.AutoSizeCol(1, 30);
            c1FlexGrid1Earn.AutoSizeCol(2, 25);
            c1FlexGridDeduct.AutoSizeCol(1, 40);
            c1FlexGridDeduct.AutoSizeCol(2, 30);

            SW.SWRowHeaderNocomp(c1FlexGridDeduct);
            SW.SWRowHeaderNocomp(c1FlexGrid1Earn);


        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Employee":
                        TxtEmployeeCode.Text = FrmView.listvar;
                        TxtEmployeeName.Text = FrmView.ListSubVar;
                        DateOfRel.Text = Convert.ToDateTime(FrmView.ListSubVar1).ToString("dd/MM/yyyy");
                        DateOfResig.Text = Convert.ToDateTime(FrmView.ListSubVar2).ToString("dd/MM/yyyy");
                        DataTable dt = new DataTable();
                        dt = BL.SelectFandFSettleName("SelectempDet", TxtEmployeeCode.Text,"","");
                        if (dt.Rows.Count > 0)
                        {
                            TxtDepartment.Text = dt.Rows[0]["DepartmentCode"].ToString();
                            TxtDeptName.Text = dt.Rows[0]["DepartmentName"].ToString();
                            TxtDesignation.Text = dt.Rows[0]["DesignationCode"].ToString();
                            TxtDesigName.Text = dt.Rows[0]["DesignationName"].ToString();
                            DateOfJoin.Text = Convert.ToDateTime(dt.Rows[0]["DateOfJoin"]).ToString("dd/MM/yyyy");
                            //if (dt.Rows[0]["BankName"].ToString() != "")
                            //{
                            //    string[] BankName = dt.Rows[0]["BankName"].ToString().Split("-".ToCharArray());
                            //    TxtBankName.Text = BankName[0];
                            //    TxtBranch.Text = BankName[1];
                            //}
                            TxtBankName.Text = dt.Rows[0]["BankName"].ToString();

                            TxtIFSC.Text = dt.Rows[0]["IFSCNo"].ToString();
                            TxtAccNo.Text = dt.Rows[0]["SalaryACNo"].ToString();
                        }
                        TxtDaysInaMon.Text = (DateTime.DaysInMonth(Convert.ToInt32(DateOfRel.Text.Substring(6, 4)), Convert.ToInt32(DateOfRel.Text.Substring(3, 2)))).ToString(); //Convert.ToDateTime(DateOfRel.Text).Day.ToString();
                        TimeSpan DaysDiff = (Convert.ToDateTime(FrmView.ListSubVar1) - Convert.ToDateTime(FrmView.ListSubVar2));
                        NpDays.Text = DaysDiff.TotalDays.ToString();
                        TxtDayspayonff.Text = DateOfRel.Text.Substring(0, 2);

                        DataTable DtSalMonYear = new DataTable();
                        DtSalMonYear = BL.SelectFandFSettleName("SalMonYear", TxtEmployeeCode.Text,"","");
                        if (DtSalMonYear.Rows.Count > 0)
                        {
                            TxtLastSalryMon.Text = DtSalMonYear.Rows[0]["PMonth"].ToString() + "-" + DtSalMonYear.Rows[0]["PYear"].ToString();
                            TxtLastSalAmt.Text = DtSalMonYear.Rows[0]["NetAmount"].ToString();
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
  
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Employee":
                       // SW.SWComSearch("Select c.EmployeeCode,EmployeeName,c.RelievingDate,ResignationDate,SwapCardNo From Tbl_EmployeeMaster A,Tbl_DesignationMaster B ,tbl_resignationApproval c where A.DesignationCode=B.DesignationCode and c.employeecode=a.EmployeeCode and c.EmployeeCode not in (Select EmployeeCode from tbl_fandfsettlementHt)", "Employee", "c.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "RelievingDate", "Relieving Date", "ResignationDate", "Resignation Date", "SwapCardNo", "SwapCard No", "", "", "", "", "", 0, "");
                        SW.SWComSearch("Select c.EmployeeCode,EmployeeName,c.RelievingDate,ResignationDate From Tbl_EmployeeMaster A,Tbl_DesignationMaster B ,tbl_resignationApproval c where A.DesignationCode=B.DesignationCode and c.employeecode=a.EmployeeCode and c.EmployeeCode not in (Select EmployeeCode from tbl_fandfsettlementHt)", "Employee", "c.EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "RelievingDate", "Relieving Date", "ResignationDate", "Resignation Date", "", "", "", "", "", "", "", 0, "");
                       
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
                //CalculateTotal();
                if (SW.ValidateForm(this))
                {
                    //if (SW.SWGridValidate(c1FlexGrid1Earn))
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void FillGrid()
        {
            try{
            DataTable DtFillEdit = new DataTable();
            DtFillEdit = BL.SelectFandFSettleName("Fill", "","","");
            c1FlexGridEdit.Rows.Count = 1;
            if (DtFillEdit.Rows.Count > 0)
            {
                for (int i = 0; i < DtFillEdit.Rows.Count; i++)
                {
                    c1FlexGridEdit.Rows.Add();
                    c1FlexGridEdit[i + 1, 1] = DtFillEdit.Rows[i]["FandFNo"].ToString();
                    c1FlexGridEdit[i + 1, 2] = Convert.ToDateTime(DtFillEdit.Rows[i]["FandFDate"]).ToString("dd/MM/yyyy");
                    c1FlexGridEdit[i + 1, 3] = DtFillEdit.Rows[i]["EmployeeCode"].ToString();
                    c1FlexGridEdit[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", DtFillEdit.Rows[i]["EmployeeCode"].ToString());
                }
            }
            c1FlexGridEdit.AutoSizeCols();
            SW.SWRowHeaderNocomp(c1FlexGridEdit);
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
                int IntIncNo;
                DateTime dt = DateTime.Now;
                IntIncNo = SW.SWGetMaxCode("Tbl_FandFsettlementHt", "IncNo", "", "AccYear", MdlAuto.StrAccYear, "");
                TxtFandFNo.Text = "FF" + Convert.ToString(String.Format("{0:D4}", IntIncNo));
                TxtFandFDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccyear.Text = MdlAuto.StrAccYear;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void InsertTable(String Type)
        {
            try
            {
                System.Data.DataTable dt = new System.Data.DataTable();
                System.Data.DataTable DtData = new System.Data.DataTable();
                System.Data.DataTable DtAllocate = new System.Data.DataTable();

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("FandFNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
                DtData.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData.Columns.Add(new DataColumn("PYear", typeof(int)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                
                String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                for (int i = 1; i < c1FlexGrid1Earn.Rows.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["FandFNo"] = TxtFandFNo.Text + "/" + TxtAccyear.Text;
                    DRow["ElementCode"] = Convert.ToString(c1FlexGrid1Earn[i, 1]);
                    DRow["Amount"] = Convert.ToDouble(c1FlexGrid1Earn[i, 2]);
                    DRow["Type"] = "Earnings";
                    DRow["SlNo"] = Convert.ToInt32(i);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                System.Data.DataTable DtData1 = new System.Data.DataTable();
                System.Data.DataTable DtAllocate1 = new System.Data.DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("FandFNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("ElementCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Amount", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData1.Columns.Add(new DataColumn("PYear", typeof(int)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 1; i < c1FlexGridDeduct.Rows.Count; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["FandFNo"] = TxtFandFNo.Text + "/" + TxtAccyear.Text;
                    DRow1["ElementCode"] = Convert.ToString(c1FlexGridDeduct[i, 1]);
                    DRow1["Amount"] = Convert.ToDouble(c1FlexGridDeduct[i, 2]);
                    DRow1["Type"] = "Deduction";
                    DRow1["SlNo"] = Convert.ToInt32(i);

                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                dt = BL.FandFSettlement(TxtFandFNo.Text + "/" + TxtAccyear.Text, TxtFandFDate.Text, TxtEmployeeCode.Text, DateOfJoin.Text, DateOfRel.Text, DateOfResig.Text,
                    TxtDaysInaMon.Text, NpDays.Text, TxtLeaveEnhance.Text, TxtDayspayonff.Text, TxtLastSalryMon.Text, TxtLastSalAmt.Text, TxtFandFNo.Text.Substring(2, 4), MdlAuto.StrAccYear,
                    MdlAuto.StrUserName, SW.SWDateNow().ToString("dd/MM/yyyy"), DtData, DtData1, Type, TxtDepartment.Text, TxtDesignation.Text,TxtEarnTotal.Text,TxtDeductTotal.Text,
                    TxtNetPay.Text,TxtSalHold.Text,TxtTotalPay.Text);
                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    c1FlexGrid1Earn.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 2, c1FlexGrid1Earn.Rows.Count, c1FlexGrid1Earn.Cols.Count);
                    c1FlexGridDeduct.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 2, c1FlexGridDeduct.Rows.Count, c1FlexGridDeduct.Cols.Count);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWFormButtonStatus(this, "Save");
                    CodeGen();

                    FillGrid();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FandF");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                // SW.VisibleF1Hlp(TxtSEmployeeCode, LblSHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FandF");
                    FrmV.ShowDialog(this);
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FandF");
                    FrmV.ShowDialog(this);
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

        public void DisplayDtTable(String Flag, String FanfNo)
        {
            try
            {
                DataTable DtEarn = new DataTable();
                c1FlexGrid1Earn.Rows.Count = 1;

                DtEarn = BL.SelectFandFSettleName("SelectEarn", FanfNo,"","");
                if (DtEarn.Rows.Count > 0)
                {
                    for (int i = 0; i < DtEarn.Rows.Count; i++)
                    {
                        c1FlexGrid1Earn.Rows.Add();
                        c1FlexGrid1Earn[i + 1, 1] = DtEarn.Rows[i]["elementCode"].ToString();
                        c1FlexGrid1Earn[i + 1, 2] = DtEarn.Rows[i]["Amount"].ToString();
                        // c1FlexGrid1Earn[i,1]=DtEarn.Rows[i][""].ToString();
                    }
                }

                DataTable DtDeduct = new DataTable();
                c1FlexGridDeduct.Rows.Count = 1;

                DtDeduct = BL.SelectFandFSettleName("SelectDeduct", FanfNo,"","");
                if (DtDeduct.Rows.Count > 0)
                {
                    for (int i = 0; i < DtDeduct.Rows.Count; i++)
                    {
                        c1FlexGridDeduct.Rows.Add();
                        c1FlexGridDeduct[i + 1, 1] = DtDeduct.Rows[i]["elementCode"].ToString();
                        c1FlexGridDeduct[i + 1, 2] = DtDeduct.Rows[i]["Amount"].ToString();
                        // c1FlexGrid1Earn[i,1]=DtEarn.Rows[i][""].ToString();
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

        public void DisplayHeader(String Flag, String FandfNo)
        {
            try
            {
                DataTable DtHd = new DataTable();
                DtHd = BL.SelectFandFSettleName("Selecthd", FandfNo,"","");
                if (DtHd.Rows.Count > 0)
                {
                    TxtDesignation.Text = DtHd.Rows[0]["DesignationCode"].ToString();
                    TxtDesigName.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", DtHd.Rows[0]["DesignationCode"].ToString());
                    TxtDepartment.Text = DtHd.Rows[0]["Departmentcode"].ToString();
                    TxtDeptName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", DtHd.Rows[0]["Departmentcode"].ToString());
                    DateOfRel.Text = Convert.ToDateTime(DtHd.Rows[0]["DateOfReleiving"]).ToString("dd/MM/yyyy");
                    DateOfResig.Text = Convert.ToDateTime(DtHd.Rows[0]["DateOfRsignation"]).ToString("dd/MM/yyyy");
                    DateOfJoin.Text = Convert.ToDateTime(DtHd.Rows[0]["DateOfJoining"]).ToString("dd/MM/yyyy");
                    TxtDaysInaMon.Text = DtHd.Rows[0]["DaysInMonth"].ToString();
                    TxtDayspayonff.Text = DtHd.Rows[0]["DaysPayOnFandF"].ToString();
                    NpDays.Text = DtHd.Rows[0]["NoticePeriod"].ToString();
                    TxtLeaveEnhance.Text = DtHd.Rows[0]["LeaveEnhancement"].ToString();
                    TxtLastSalryMon.Text = DtHd.Rows[0]["LastSalaryPaidMon"].ToString();
                    TxtLastSalAmt.Text = DtHd.Rows[0]["LastSalaryPaidAmt"].ToString();
                    TxtEarnTotal.Text = DtHd.Rows[0]["TotalEarning"].ToString();
                    TxtDeductTotal.Text = DtHd.Rows[0]["TotalDeduct"].ToString();
                    TxtNetPay.Text = DtHd.Rows[0]["NetPay"].ToString();
                    TxtSalHold.Text = DtHd.Rows[0]["SalaryHold"].ToString();
                    TxtTotalPay.Text = DtHd.Rows[0]["TotalPayable"].ToString();

                    DataTable dtBank = new DataTable();
                    dtBank = BL.SelectFandFSettleName("SelectempDet", TxtEmployeeCode.Text, "", "");
                    if (dtBank.Rows.Count > 0)
                    {
                        TxtBankName.Text = dtBank.Rows[0]["BankName"].ToString();
                        TxtIFSC.Text = dtBank.Rows[0]["IFSCNo"].ToString();
                        TxtAccNo.Text = dtBank.Rows[0]["SalaryACNo"].ToString();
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

        private void c1FlexGridEdit_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = c1FlexGridEdit.Row;
                if (Convert.ToString(c1FlexGridEdit[selectedRow, 1]) != "")
                {
                    if (c1FlexGridEdit.ColSel == 5)
                    {
                        SW.SetFunctionalrights("HR", "Final Settlement");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string[] Entryno = (c1FlexGridEdit[selectedRow, 1]).ToString().Split("/".ToCharArray());
                        TxtFandFNo.Text = Entryno[0];
                        TxtAccyear.Text = Entryno[1];
                        TxtEmployeeCode.Text = Convert.ToString(c1FlexGridEdit[selectedRow, 3]);
                        TxtEmployeeName.Text = Convert.ToString(c1FlexGridEdit[selectedRow, 4]);

                        TxtFandFDate.Text = Convert.ToDateTime(c1FlexGridEdit[selectedRow, 2]).ToString("dd/MM/yyyy");
                        DisplayDtTable("SelectDt", Convert.ToString(c1FlexGridEdit[selectedRow, 1]));
                        DisplayHeader("Selecthd", Convert.ToString(c1FlexGridEdit[selectedRow, 1]));

                        tabControl1.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (c1FlexGridEdit.ColSel == 6)
                    {
                        SW.SetFunctionalrights("HR", "Final Settlement");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectFandFSettleName("Delete", Convert.ToString(c1FlexGridEdit[selectedRow, 1]),"","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                // TxtSEntNo.Clear();
                                FillGrid();
                                CodeGen();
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
            CodeGen();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("HR", "Final Settlement");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                c1FlexGrid1Earn.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 2, c1FlexGrid1Earn.Rows.Count, c1FlexGrid1Earn.Cols.Count);
                c1FlexGridDeduct.Clear(C1.Win.C1FlexGrid.ClearFlags.Content, 1, 2, c1FlexGridDeduct.Rows.Count, c1FlexGridDeduct.Cols.Count);
                //c1FlexGrid1Earn.Rows.Count = 2;
                //c1FlexGridDeduct.Rows.Count = 2;
                FlexGridRows();
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                FillGrid();
                TxtEmployeeCode.Focus();
                FillGrid();
                CodeGen();
                TxtSalHold.Text = "0.00";
            }
        }

        private void Process_Click(object sender, EventArgs e)
        {
            try
            {
                String MonthNo = Convert.ToDateTime(TxtFandFDate.Text).ToString("dd");
                string Year = Convert.ToDateTime(TxtFandFDate.Text).ToString("yyyy");
                System.Data.DataTable DtDataSelect = new System.Data.DataTable();

                DtDataSelect = BL.SelectFandFSettle(MonthNo.ToString(), Year, MdlAuto.StrAccYear, "", TxtEmployeeCode.Text, MonthNo);
                if (DtDataSelect.Rows.Count > 0)
                {
                    c1FlexGrid1Earn[1, 2] = DtDataSelect.Rows[0]["EarningsAmount1"].ToString();
                    c1FlexGrid1Earn[2, 2] = DtDataSelect.Rows[0]["EarningsAmount2"].ToString();
                    c1FlexGrid1Earn[3, 2] = DtDataSelect.Rows[0]["EarningsAmount3"].ToString();
                    c1FlexGrid1Earn[4, 2] = DtDataSelect.Rows[0]["EarningsAmount4"].ToString();
                    c1FlexGrid1Earn[5, 2] = DtDataSelect.Rows[0]["EarningsAmount5"].ToString();
                    c1FlexGrid1Earn[6, 2] = DtDataSelect.Rows[0]["OTHrsAmount"].ToString();
                    c1FlexGrid1Earn[7, 2] = DtDataSelect.Rows[0]["EarningsAmount7"].ToString();
                    c1FlexGrid1Earn[8, 2] = DtDataSelect.Rows[0]["EarningsAmount8"].ToString();

                    c1FlexGridDeduct[1, 2] = DtDataSelect.Rows[0]["DeductionAmount1"].ToString();
                    c1FlexGridDeduct[2, 2] = DtDataSelect.Rows[0]["DeductionAmount2"].ToString();
                    c1FlexGridDeduct[3, 2] = DtDataSelect.Rows[0]["DeductionAmount3"].ToString();
                   
                   
                }

                System.Data.DataTable DtLoan = new System.Data.DataTable();
                DtLoan = BL.SelectFandFSettleName("SelectLoan", TxtEmployeeCode.Text, "", "");
                if (DtLoan.Rows.Count > 0)
                {
                    c1FlexGridDeduct[6, 2] = DtLoan.Rows[0]["Balance"].ToString();
                }

                DataTable DtMobDed = new DataTable();
                DtMobDed = BL.SelectFandFSettleName("SalProcess", MonthNo, Year, "");
                if (DtMobDed.Rows.Count > 0)
                {
                    c1FlexGridDeduct[7, 2] = 0.00;
                }
                else
                {
                    DataTable DtMobileDed = new DataTable();
                    DtMobileDed = BL.SelectFandFSettleName("MobileDeduction", TxtEmployeeCode.Text, Year, MonthNo);
                    if (DtMobileDed.Rows.Count > 0)
                    {
                        c1FlexGridDeduct[7, 2] = DtMobileDed.Rows[0]["DeductiomAmount"].ToString();
                    }
                }

                DataTable DtReimr = new DataTable();
                DtReimr = BL.SelectFandFSettleName("SelectReimbruse(Tax)", TxtEmployeeCode.Text, MdlAuto.StrAccYear, "");
                if (DtReimr.Rows.Count > 0)
                {
                    c1FlexGrid1Earn[9, 2] = Convert.ToDouble(DtReimr.Rows[0]["CurYearReimbElig"]) - Convert.ToDouble(DtReimr.Rows[0]["ReimbrAmount"]);
                }

                //SW.SWRowHeaderNocomp(c1FlexGridEdit);
                //SW.SWRowHeaderNocomp(c1FlexGridEdit);



                Calculation();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Calculation()
        {
            double amount = 0.0, TotalAmount = 0.00;
            for (int i = 1; i < c1FlexGrid1Earn.Rows.Count; i++)
            {
                amount = Convert.ToDouble(c1FlexGrid1Earn[i, 2]);
                TotalAmount = TotalAmount + amount;
            }
            TxtEarnTotal.Text = TotalAmount.ToString();

            double amount1 = 0.0, TotalAmount1 = 0.00;
            for (int j = 1; j < c1FlexGridDeduct.Rows.Count; j++)
            {
                amount1 = Convert.ToDouble(c1FlexGridDeduct[j, 2]);
                TotalAmount1 = TotalAmount1 + amount1;
            }
            TxtDeductTotal.Text = TotalAmount1.ToString();
            TxtNetPay.Text = (Convert.ToDouble(TxtEarnTotal.Text) - Convert.ToDouble(TxtDeductTotal.Text)).ToString();
            if (TxtSalHold.Text != "")
            {
                TxtTotalPay.Text = (Convert.ToDouble(TxtNetPay.Text) + Convert.ToDouble(TxtSalHold.Text)).ToString();
            }
            else
            {
                TxtTotalPay.Text = (Convert.ToDouble(TxtNetPay.Text)).ToString();
            }
        }

        private void TxtFandFNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFandFNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSalHold_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtSalHold.Text, e);
            }  
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalPay_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetPay_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtNetPay_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotalPay_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeductTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeductTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeptName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDesigName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDesigName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDeptName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void c1FlexGrid1Earn_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    c1FlexGrid1Earn.Rows.Remove(c1FlexGrid1Earn.RowSel);
                }
                else
                {
                    return;
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                c1FlexGrid1Earn.Rows.Insert(c1FlexGrid1Earn.RowSel);
            }
        }

        private void c1FlexGridDeduct_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?",SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    c1FlexGridDeduct.Rows.Remove(c1FlexGridDeduct.RowSel);
                }
                else
                {
                    return;
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                c1FlexGrid1Earn.Rows.Insert(c1FlexGrid1Earn.RowSel);
            }
        }

        private void TxtBankName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtBranch_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtIFSC_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtBankName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtIFSC_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSalHold_TextChanged(object sender, EventArgs e)
        {
            Calculation();
        }

        private void c1FlexGrid1Earn_AfterEdit(object sender, RowColEventArgs e)
        {
            Calculation();
        }

        private void c1FlexGridDeduct_AfterEdit(object sender, RowColEventArgs e)
        {
            Calculation();
        }

        private void FrmFandFSett_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("HR", "Final Settlement");
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtFandFDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtFandFDate);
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
