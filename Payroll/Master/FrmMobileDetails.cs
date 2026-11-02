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
    public partial class FrmMobileDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        int IncNo;
        int GenIncNo;
        String StrAction, StrErrorResult;
        public FrmMobileDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmScheduleDetails_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSchedule);
                SW.SWRowHeaderNo(GrdSchedule);
                SW.SetFunctionalrights("HR", "Mobile Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                ChkReAssign.Visible = true;
                GrbReAsign.Visible = true;
                GrbReAsign.Enabled = false;
                ChkReAssign.Enabled = false;
                AutoComplete();
                TxtMobileNo.Focus();
                CmbStatus.Text = "Active";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen1()
        {
            if (StrAction == "Save")
            {
                if (CmbMobileProvider.Text == "General")
                {
                    GenIncNo = SW.SWGetMaxCode("Tbl_MobileDetails", "GeneralIncNo", "", "", MdlAuto.StrAccYear, "");
                    TxtEmpCode.Text = "GM" + Convert.ToString(String.Format("{0:D4}", GenIncNo));
                    TxtEntryNo.Text = "G" + Convert.ToString(String.Format("{0:D4}", GenIncNo));

                }
            }
            else
            {
                if (BtnSubmit.Text == "&Update")
                {
                    GenIncNo = SW.SWGetMaxCode("Tbl_MobileDetails", "GeneralIncNo", "", "", MdlAuto.StrAccYear, "");
                    TxtEmpCode1.Text = "GM" + Convert.ToString(String.Format("{0:D4}", GenIncNo));
                    TxtEntryNo1.Text = "G" + Convert.ToString(String.Format("{0:D4}", GenIncNo));
                }
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertScheduleDetails(StrFlagtype);
            }
            if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertScheduleDetails(StrFlagtype);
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
                    if (SW.SWGridValidate(GrdSchedule))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            GrbReAsign.Enabled = false;
                            ChkReAssign.Enabled = false;
                            CmbStatus.SelectedIndex = -1;
                            CmbMobileProvider.SelectedIndex = -1;
                            CmbMobileProv1.SelectedIndex = -1;
                            Cmbstatus1.SelectedIndex = -1;
                            TxtMobileNo.Clear();
                            TxtEmpName.Clear();
                            TxtEmpCode.Clear();
                            TxtDepartmentName.Clear();
                            TxtDesignationName.Clear();
                            TxtRegion.Clear();
                            TxtZone.Clear();
                            TxtLimit.Clear();
                            CmbStatus.Text = "Active";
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
                    SW.SetFunctionalrights("HR", "Mobile Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    GrbReAsign.Enabled = false;
                    ChkReAssign.Enabled  = false;
                    AutoComplete();
                    CmbStatus.SelectedIndex = -1;
                    CmbMobileProvider.SelectedIndex = -1;
                    CmbMobileProv1.SelectedIndex = -1;
                    Cmbstatus1.SelectedIndex = -1;
                    CmbStatus.Text = "Active";
                    CodeGen();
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
        public void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_MobileDetails", "IncNo", "", "AccYear", MdlAuto.StrAccYear, "");
            TxtEntryNo.Text = Convert.ToString(String.Format("{0:D4}", IncNo));
            TxtAccYear.Text = MdlAuto.StrAccYear;
        }

        private void InsertScheduleDetails(String Type)
        {
            int ChkAct = 0;
   
                if (CmbMobileProvider.Text == "General")
                {
                    dt.Rows.Clear();
                    DataTable DtData2 = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataRow DRow2 = null;
                    DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    //  DtData2.Columns.Add(new DataColumn("IncNo", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("AccYear", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("MobileNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("LimitValue", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("UserId", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("EntryDate", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("Region", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("Zone", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("MobileProvider", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("ActiveStatus", typeof(String)));
                    DtData2.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("ChkActual", typeof(int)));
                    DtData2.Columns.Add(new DataColumn("GeneralIncNo", typeof(int)));

                    // CodeGen1();

                    DRow2 = DtData2.NewRow();
                    DRow2["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccYear.Text;
                    //DRow2["IncNo"] = TxtEntryNo.Text;//.Substring(3, 1);
                    DRow2["AccYear"] = TxtAccYear.Text;
                    DRow2["MobileNo"] = TxtMobileNo.Text;
                    DRow2["EmployeeCode"] = TxtEmpCode.Text;
                    DRow2["EmployeeName"] = TxtEmpName.Text;
                    DRow2["LimitValue"] = TxtLimit.Text;
                    DRow2["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow2["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow2["DepartmentCode"] = TxtDepartmentCode.Text;
                    DRow2["DesignationCode"] = TxtDesignationCode.Text;
                    DRow2["Region"] = TxtRegion.Text;
                    DRow2["Zone"] = TxtZone.Text;
                    DRow2["MobileProvider"] = CmbMobileProvider.Text;
                    DRow2["ActiveStatus"] = CmbStatus.Text;

                    if (ChkActuals.Checked == true)
                    {
                        ChkAct = 1;
                    }
                    else
                    {
                        ChkAct = 0;
                    }
                    DRow2["ChkActual"] = ChkAct;
                    DRow2["GeneralIncNo"] = TxtEntryNo.Text.Substring(1, 4);

                    DtData2.Rows.Add(DRow2);
                    DtAllocate = DtData2;

                    dt = BL.MobileDetails(TxtEntryNo.Text + '/' + TxtAccYear.Text, Type, DtAllocate);
                }
                else
                {
                    dt.Rows.Clear();
                    DataTable DtData = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataRow DRow = null;
                    DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    DtData.Columns.Add(new DataColumn("IncNo", typeof(int)));
                    DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));
                    DtData.Columns.Add(new DataColumn("MobileNo", typeof(string)));
                    DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                    DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                    DtData.Columns.Add(new DataColumn("LimitValue", typeof(string)));
                    DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
                    DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
                    DtData.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
                    DtData.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
                    DtData.Columns.Add(new DataColumn("Region", typeof(string)));
                    DtData.Columns.Add(new DataColumn("Zone", typeof(string)));
                    DtData.Columns.Add(new DataColumn("MobileProvider", typeof(string)));
                    DtData.Columns.Add(new DataColumn("ActiveStatus", typeof(String)));
                    DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData.Columns.Add(new DataColumn("ChkActual", typeof(int)));
                    // DtData.Columns.Add(new DataColumn("GeneralIncNo", typeof(int)));
                    //CodeGen();
                    DRow = DtData.NewRow();
                    string com = TxtEntryNo.Text + '/' + TxtAccYear.Text;
                    DRow["EntryNo"] = com;
                    DRow["IncNo"] = TxtEntryNo.Text;//.Substring(3, 1);
                    DRow["AccYear"] = TxtAccYear.Text;
                    DRow["MobileNo"] = TxtMobileNo.Text;
                    DRow["EmployeeCode"] = TxtEmpCode.Text;
                    DRow["EmployeeName"] = TxtEmpName.Text;
                    DRow["LimitValue"] = TxtLimit.Text;
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow["DepartmentCode"] = TxtDepartmentCode.Text;
                    DRow["DesignationCode"] = TxtDesignationCode.Text;
                    DRow["Region"] = TxtRegion.Text;
                    DRow["Zone"] = TxtZone.Text;
                    DRow["MobileProvider"] = CmbMobileProvider.Text;
                    DRow["ActiveStatus"] = CmbStatus.Text;

                    if (ChkActuals.Checked == true)
                    {
                        ChkAct = 1;
                    }
                    else
                    {
                        ChkAct = 0;
                    }
                    DRow["ChkActual"] = ChkAct;
                    // DRow["GeneralIncNo"] = TxtEntryNo.Text;

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                    dt = BL.MobileDetails(TxtEntryNo.Text + '/' + TxtAccYear.Text, Type, DtAllocate);
                }

            if (ChkReAssign.Checked == true)
            {

                //int ChkAct = 1;
                if (CmbMobileProvider.Text == "General")
                {
                    dt.Rows.Clear();
                    DataTable DtData3 = new DataTable();
                    DataTable DtAllocate = new DataTable();
                    DataRow DRow3 = null;
                    DtData3.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    //  DtData2.Columns.Add(new DataColumn("IncNo", typeof(int)));
                    DtData3.Columns.Add(new DataColumn("AccYear", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("MobileNo", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("LimitValue", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("UserId", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("EntryDate", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("Region", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("Zone", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("MobileProvider", typeof(string)));
                    DtData3.Columns.Add(new DataColumn("ActiveStatus", typeof(String)));
                    DtData3.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData3.Columns.Add(new DataColumn("ChkActual", typeof(int)));
                    DtData3.Columns.Add(new DataColumn("GeneralIncNo", typeof(int)));

                 //   CodeGen1();

                    DRow3 = DtData3.NewRow();
                    DRow3["EntryNo"] = TxtEntryNo1.Text + '/' + TxtAccYear.Text;
                    //    DRow2["IncNo"] = TxtEntryNo.Text;//.Substring(3, 1);
                    DRow3["AccYear"] = TxtAccYear.Text;
                    DRow3["MobileNo"] = TxtMobileNo1.Text;
                    DRow3["EmployeeCode"] = TxtEmpCode1.Text;
                    DRow3["EmployeeName"] = TxtEmpName1.Text;
                    DRow3["LimitValue"] = TxtLimit1.Text;
                    DRow3["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow3["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow3["DepartmentCode"] = TxtDepartmentCode.Text;
                    DRow3["DesignationCode"] = TxtDesignationCode.Text;
                    DRow3["Region"] = TxtRegion1.Text;
                    DRow3["Zone"] = TxtZone1.Text;
                    DRow3["MobileProvider"] = CmbMobileProv1.Text;
                    DRow3["ActiveStatus"] = Cmbstatus1.Text;

                    if (ChkActuals.Checked == true)
                    {
                        ChkAct = 1;
                    }
                    else
                    {
                        ChkAct = 0;
                    }
                    DRow3["ChkActual"] = ChkAct;
                    DRow3["GeneralIncNo"] = TxtEntryNo1.Text.Substring(1, 4);

                    DtData3.Rows.Add(DRow3);
                    DtAllocate = DtData3;

                    dt = BL.MobileDetails(TxtEntryNo1.Text + '/' + TxtAccYear.Text, Type, DtAllocate);
                }
                else
                {
                //    dt.Rows.Clear();
                //    DataTable DtData = new DataTable();
                //    DataTable DtAllocate = new DataTable();
                //    DataRow DRow = null;
                //    DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("IncNo", typeof(int)));
                //    DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("MobileNo", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("LimitValue", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("Region", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("Zone", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("MobileProvider", typeof(string)));
                //    DtData.Columns.Add(new DataColumn("ActiveStatus", typeof(String)));
                //    DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                //    DtData.Columns.Add(new DataColumn("ChkActual", typeof(int)));
                //    // DtData.Columns.Add(new DataColumn("GeneralIncNo", typeof(int)));
                //    //CodeGen();
                //    DRow = DtData.NewRow();
                //    string com = TxtEntryNo.Text + '/' + TxtAccYear.Text;
                //    DRow["EntryNo"] = com;
                //    DRow["IncNo"] = TxtEntryNo.Text;//.Substring(3, 1);
                //    DRow["AccYear"] = TxtAccYear.Text;
                //    DRow["MobileNo"] = TxtMobileNo.Text;
                //    DRow["EmployeeCode"] = TxtEmpCode.Text;
                //    DRow["EmployeeName"] = TxtEmpName.Text;
                //    DRow["LimitValue"] = TxtLimit.Text;
                //    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                //    DRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                //    DRow["DepartmentCode"] = TxtDepartmentCode.Text;
                //    DRow["DesignationCode"] = TxtDesignationCode.Text;
                //    DRow["Region"] = TxtRegion.Text;
                //    DRow["Zone"] = TxtZone.Text;
                //    DRow["MobileProvider"] = CmbMobileProvider.Text;
                //    DRow["ActiveStatus"] = CmbStatus.Text;

                //    if (ChkActuals.Checked == true)
                //    {
                //        ChkAct = 1;
                //    }
                //    else
                //    {
                //        ChkAct = 0;
                //    }
                //    DRow["ChkActual"] = ChkAct;
                //    // DRow["GeneralIncNo"] = TxtEntryNo.Text;

                //    DtData.Rows.Add(DRow);
                //    DtAllocate = DtData;

                //    dt = BL.MobileDetails(TxtEntryNo.Text + '/' + TxtAccYear.Text, Type, DtAllocate);
                //}
                ////else

                //{
                   // int ChkAct1 = 0;
                    dt.Rows.Clear();
                    DataTable DtData1 = new DataTable();
                    DataTable DtAllocate1 = new DataTable();
                    DataRow DRow1 = null;
                    DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("IncNo", typeof(int)));
                    DtData1.Columns.Add(new DataColumn("AccYear", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("MobileNo", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("LimitValue", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("UserId", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("EntryDate", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("DepartmentCode", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("Region", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("Zone", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("MobileProvider", typeof(string)));
                    DtData1.Columns.Add(new DataColumn("ActiveStatus", typeof(String)));
                    DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));
                    DtData1.Columns.Add(new DataColumn("ChkActual", typeof(int)));
                  //  DtData1.Columns.Add(new DataColumn("GeneralIncNo", typeof(int)));

                   CodeGen();

                    DRow1 = DtData1.NewRow();
                    DRow1["EntryNo"] = TxtEntryNo.Text + '/' + TxtAccYear.Text;
                    DRow1["IncNo"] = TxtEntryNo.Text;//.Substring(3, 1);
                    DRow1["AccYear"] = TxtAccYear.Text;
                    DRow1["MobileNo"] = TxtMobileNo1.Text;
                    DRow1["EmployeeCode"] = TxtEmpCode1.Text;
                    DRow1["EmployeeName"] = TxtEmpName1.Text;
                    DRow1["LimitValue"] = TxtLimit1.Text;
                    DRow1["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow1["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                    DRow1["DepartmentCode"] = TxtDepCode1.Text;
                    DRow1["DesignationCode"] = TxtDesCode1.Text;
                    DRow1["Region"] = TxtRegion1.Text;
                    DRow1["Zone"] = TxtZone1.Text;
                    DRow1["MobileProvider"] = CmbMobileProv1.Text;
                    DRow1["ActiveStatus"] = Cmbstatus1.Text;

                    if (ChkActuals1.Checked == true)
                    {
                        ChkAct = 1;
                    }
                    else
                    {
                        ChkAct = 0;
                    }
                    DRow1["ChkActual"] = ChkAct;
                 //   DRow1["GeneralIncNo"] = TxtEntryNo.Text.Substring(3, 1);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;

                    dt = BL.MobileDetails(TxtEntryNo.Text + '/' + TxtAccYear.Text, Type, DtAllocate1);
                }

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("HR", "Mobile Details");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    CodeGen();
                    TxtMobileNo.Clear();
                    TxtEmpName.Clear();
                    TxtEmpCode.Clear();
                    TxtDepartmentName.Clear();
                    TxtDesignationName.Clear();
                    TxtRegion.Clear();
                    TxtZone.Clear();
                    TxtLimit.Clear();
                    AutoComplete();
                }
                else
                {
                    MessageBox.Show("Error Result :" + StrErrorResult.ToString());
                }
            }
        }
    

        private void FillGrid()
        {
            GrdSchedule.Rows.Clear();
            DataTable selectdtData = new DataTable();
            selectdtData = BL.selectMobileDetails("Select", "", "");
            if (selectdtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectdtData.Rows.Count; i++)
                {
                    GrdSchedule.Rows.Add();
                    GrdSchedule.Rows[i].Cells[0].Value = selectdtData.Rows[i]["MobileNo"].ToString();
                    GrdSchedule.Rows[i].Cells[1].Value = selectdtData.Rows[i]["EmployeeCode"].ToString();
                    GrdSchedule.Rows[i].Cells[2].Value = selectdtData.Rows[i]["EmployeeName"].ToString();
                   
                    //GrdSchedule.Rows[i].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Department); //selectdtData.Rows[i]["DepartmentName"].ToString();
                    //GrdSchedule.Rows[i].Cells[4].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", Designation); //selectdtData.Rows[i]["DepartmentName"].ToString();
                    GrdSchedule.Rows[i].Cells[5].Value = selectdtData.Rows[i]["MobileProvider"].ToString();
                    GrdSchedule.Rows[i].Cells[6].Value = selectdtData.Rows[i]["LimitValue"].ToString();
                    GrdSchedule.Rows[i].Cells[9].Value = selectdtData.Rows[i]["EntryNo"].ToString();

                    String Department = selectdtData.Rows[i]["DepartmentCode"].ToString();
                    String Designation = selectdtData.Rows[i]["DesignationCode"].ToString();
                    DataTable dt1 = new DataTable();
                    dt1 = BL.selectMobileDetails("DepartmentName", Department, "");
                    if (dt1.Rows.Count > 0)
                    {
                        GrdSchedule.Rows[i].Cells[3].Value = dt1.Rows[0]["DepartmentName"].ToString();
                    }
                    DataTable dt2 = new DataTable();
                    dt2 = BL.selectMobileDetails("DesignationName", Designation, "");
                    if (dt2.Rows.Count > 0)
                    {
                        GrdSchedule.Rows[i].Cells[4].Value = dt2.Rows[0]["DesignationName"].ToString();
                    }
                }
            }

          
        }

        private void GrdSchedule_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void GrdSchedule_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchedule);
        }

        private void FrmScheduleDetails_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Mobile Details");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmScheduleDetails_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "MobileDetails":
                    SW.SWComSearch("select distinct a.EmployeeCode,a.EmployeeName,b.DepartmentName,c.DesignationName from Tbl_EmployeeMaster a,Tbl_DepartmentMaster b,Tbl_DesignationMaster c where a.DepartmentCode=b.DepartmentCode and a.DesignationCode=c.DesignationCode and b.DepartmentCode=c.DepartmentCode", "MobileDetails", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "b.DepartmentName", "Department Name", "c.DesignationName", "Designation Name", "", "", "", "", "", "", "", 0, "");

                    //SW.SWComSearch("select EmployeeCode,EmployeeName, DepartmentName,DesignationName from Tbl_EmployeeMaster", "MobileDetails", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "DepartmentName", "Department Name", "DesignationName", "Designation Name", "", "", "", "", "", "", "", 0, "");
                    break;

                case "MobileDetailsEdit":
                    SW.SWComSearch("select distinct MobileNo,EmployeeCode,EmployeeName from Tbl_MobileDetails", "MobileDetailsEdit", "MobileNo", "EmployeeCode", this, "", "Mobile No", "Employee Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                
               
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MobileDetails":

                    if (ChkReAssign.Checked == true)
                    {
                        TxtEmpCode1.Text = FrmView.listvar;
                        TxtEmpName1.Text = FrmView.ListSubVar;
                        TxtDepartment1.Text = FrmView.ListSubVar1;
                        TxtDesignation1.Text = FrmView.ListSubVar2;

                        DataTable dtd = new DataTable();
                        dtd = BL.selectMobileDetails("DepartmentCode", FrmView.ListSubVar1, "");
                        if (dtd.Rows.Count > 0)
                        {
                            TxtDepCode1.Text = dtd.Rows[0]["DepartmentCode"].ToString();
                        }

                        DataTable dt2 = new DataTable();
                        dt2 = BL.selectMobileDetails("DesignationCode", FrmView.ListSubVar2, "");
                        if (dt2.Rows.Count > 0)
                        {
                            TxtDesCode1.Text = dt2.Rows[0]["DesignationCode"].ToString();
                        }
                        dt = BL.selectMobileDetails("SelectLimVal", TxtDesignationCode.Text, TxtDesignation1.Text);
                        if (dt.Rows.Count > 0)
                        {
                            TxtLimit1.Text = dt.Rows[0]["MobileAmt"].ToString();
                        }
                        else
                        {
                            TxtLimit1.Text = "0.00";
                        }

                        DataTable dt1 = new DataTable();
                        int Actuals = 0;
                        dt1 = BL.selectMobileDetails("ChkStatus", TxtDesignationCode.Text, TxtDesignation1.Text);
                        if (dt1.Rows.Count > 0)
                        {
                            String Actus = dt1.Rows[0]["ChkMobileEligible"].ToString();
                            if (Actus == "")
                            {
                                ChkActuals1.Checked = false;
                            }
                        }
                        if (dt1.Rows.Count > 0)
                        {
                            Actuals = Convert.ToInt32(dt1.Rows[0]["ChkMobileEligible"]);
                            if (Actuals == 1)
                            {
                                ChkActuals1.Checked = true;
                            }
                            else
                            {
                                ChkActuals1.Checked = false;

                            }
                        }
                        TxtRegion1.Focus();
                    }
                    else
                    {
                        TxtEmpCode.Text = FrmView.listvar;
                        TxtEmpName.Text = FrmView.ListSubVar;
                        TxtDepartmentName.Text = FrmView.ListSubVar1;
                        TxtDesignationName.Text = FrmView.ListSubVar2;

                        DataTable dtd = new DataTable();
                        dtd = BL.selectMobileDetails("DepartmentCode", FrmView.ListSubVar1, "");
                        if (dtd.Rows.Count > 0)
                        {
                            TxtDepartmentCode.Text = dtd.Rows[0]["DepartmentCode"].ToString();
                        }

                        DataTable dt2 = new DataTable();
                        dt2 = BL.selectMobileDetails("DesignationCode", FrmView.ListSubVar2, "");
                        if (dt2.Rows.Count > 0)
                        {
                            TxtDesignationCode.Text = dt2.Rows[0]["DesignationCode"].ToString();
                        }

                        dt = BL.selectMobileDetails("SelectLimVal", TxtDesignationCode.Text, TxtDesignationName.Text);
                        if (dt.Rows.Count > 0)
                        {
                            TxtLimit.Text = dt.Rows[0]["MobileAmt"].ToString();
                        }
                        else
                        {
                            TxtLimit.Text = "0.00";
                        }
                        int Actuals = 0;
                        DataTable dt1 = new DataTable();
                        dt1 = BL.selectMobileDetails("ChkStatus", TxtDesignationCode.Text, TxtDesignationName.Text);
                        if (dt1.Rows.Count > 0)
                        {
                            String Actus = dt1.Rows[0]["ChkMobileEligible"].ToString();
                            if (Actus == "")
                            {
                                ChkActuals.Checked = false;
                            }
                        }
                        if (dt1.Rows.Count > 0)
                        {
                            Actuals = Convert.ToInt32(dt1.Rows[0]["ChkMobileEligible"]);
                            if (Actuals == 1)
                            {
                                ChkActuals.Checked = true;
                            }
                            else
                            {
                                ChkActuals.Checked = false;

                            }
                        }
                        TxtRegion.Focus();
                    }
                    
                    break;

                case "MobileDetailsEdit":
                    TxtsMobileNo.Text = FrmView.listvar;
                    break;
            }
        }

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbMobileProvider.Text == "")
            {
                MessageBox.Show("Select The MobileProvider" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbMobileProvider.Focus();
            }
            else
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("MobileDetails");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                else
                {
                    e.Handled = true;
                }
            }
        }
        

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            if (CmbMobileProvider.Text == "")
            {
                MessageBox.Show("Select The MobileProvider" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbMobileProvider.Focus();
            }
            else
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbMobileProvider.Text != "General")
                    {
                        Callsearch("MobileDetails");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                        FrmV.ShowDialog(this);
                    }

                }
            }
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbMobileProvider.Text == "")
            {
                MessageBox.Show("Select The MobileProvider" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbMobileProvider.Focus();
            }
            else
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbMobileProvider.Text != "General")
                    {
                        if (e.KeyCode == Keys.F1)
                        {
                            Callsearch("MobileDetails");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                            FrmV.ShowDialog(this);
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    e.Handled = true;
                }
            }
        }

        private void ChkActuals_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkActuals.Checked == true)
            {
                TxtLimit.Enabled = false;
            }
            else
            {
                TxtLimit.Enabled = true;
            }
        }

        private void TxtLimit_Validated(object sender, EventArgs e)
        {
            double Amount = 0.00;
            dt = BL.selectMobileDetails("SelectLimVal", TxtDesignationCode.Text, TxtDesignationName.Text);
            if (dt.Rows.Count > 0)
            {
                Amount = Convert.ToDouble(dt.Rows[0]["MobileAmt"]);

                double Amount1 = 0.00;
                Amount1 = Convert.ToDouble(TxtLimit.Text);

                if (Amount1 > Amount)
                {
                    MessageBox.Show("Amount Should Greater Than '" + Amount + "'", SW.strCompanyName);
                    TxtLimit.Text="0.00";
                }
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                    //CodeGen1();
                    CmbMobileProvider.SelectedIndex = -1;
                    CmbMobileProvider.Text = "";
                    CmbMobileProv1.SelectedIndex = -1;
                    CmbMobileProv1.Text = "";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        CodeGen();
                        StrAction = "Save";
                        GrbReAsign.Enabled = false;
                        ChkReAssign.Enabled = false;
                        CmbMobileProvider.SelectedIndex = -1;
                        CmbMobileProvider.Text = "";
                        CmbMobileProv1.SelectedIndex = -1;
                        CmbMobileProv1.Text = "";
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

        private void GrdSchedule_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSchedule.CurrentCell.ColumnIndex == 7)
                    {
                        FrmMobileDetails_Activated("", e);
                        SW.SetFunctionalrights("HR", "Mobile Details");
                        StrAction = "Update";
                        TxtMobileNo.Text = GrdSchedule.CurrentRow.Cells[0].Value.ToString();
                        TxtEmpCode.Text = GrdSchedule.CurrentRow.Cells[1].Value.ToString();
                        TxtEmpName.Text = GrdSchedule.CurrentRow.Cells[2].Value.ToString();
                        TxtDepartmentName.Text = Convert.ToString(GrdSchedule.CurrentRow.Cells[3].Value);
                        TxtDesignationName.Text = Convert.ToString(GrdSchedule.CurrentRow.Cells[4].Value);
                        TxtDepartmentCode.Text = SW.SWGetTblFld("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", TxtDepartmentName.Text, "", "", "", "");
                        TxtDesignationCode.Text = SW.SWGetTblFld("DesignationCode", "Tbl_DesignationMaster", "DesignationName", TxtDesignationName.Text, "", "", "", "");
                        TxtAccYear.Text = GrdSchedule.CurrentRow.Cells[9].Value.ToString().Substring(5, 9);
                        CmbMobileProvider.Text = GrdSchedule.CurrentRow.Cells[5].Value.ToString();
                        TxtLimit.Text = GrdSchedule.CurrentRow.Cells[6].Value.ToString();
                        if (CmbMobileProvider.Text == "General")
                        {
                            TxtEntryNo.Text = GrdSchedule.CurrentRow.Cells[9].Value.ToString().Substring(0, 5);
                        }
                        else
                        {
                            TxtEntryNo.Text = GrdSchedule.CurrentRow.Cells[9].Value.ToString().Substring(0, 4);
                        }
                        TxtEmpCode1.Clear();

                        dt = BL.selectMobileDetails("SelectHt", (GrdSchedule.CurrentRow.Cells[9].Value.ToString()), "");
                        if (dt.Rows.Count > 0)
                        {
                            TxtRegion.Text = dt.Rows[0]["Region"].ToString();
                            TxtZone.Text = dt.Rows[0]["Zone"].ToString();
                            CmbStatus.Text = dt.Rows[0]["ActiveStatus"].ToString();
                            int chkact = 0;
                            chkact = Convert.ToInt32(dt.Rows[0]["ChkActual"].ToString());
                            if (chkact == 1)
                            {
                                ChkActuals.Checked = true;
                            }
                            else if (chkact == 0)
                            {
                                ChkActuals.Checked = false;
                            }
                        }

                        //GrbReAsign.Visible = true;
                        ChkReAssign.Visible = true;
                        ChkReAssign.Enabled = true;
                        tabControl1.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        AutoComplete();

                    }
                    else if (GrdSchedule.CurrentCell.ColumnIndex == 8)
                    {
                        FrmMobileDetails_Activated("", e);
                        SW.SetFunctionalrights("HR", "Mobile Details");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Request", "Tbl_LeaveRequestApproval", "LeaveRequestNo", Convert.ToString(GrdSchedule.CurrentRow.Cells[0].Value), "", "", "Approval") == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.selectMobileDetails("Delete",Convert.ToString(GrdSchedule.CurrentRow.Cells[9].Value),"");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                AutoComplete();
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMobileDetails_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Mobile Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Mobile Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkReAssign_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkReAssign.Checked == true)
            {
                GrbReAsign.Visible = true;
                GrbReAsign.Enabled = true;
                TxtMobileNo1.Text = TxtMobileNo.Text;
                CmbStatus.Text  = "InActive";
                Cmbstatus1.Text = "Active";
            }
            else if(ChkReAssign.Checked==false)
            {
                GrbReAsign.Enabled = false;
                TxtMobileNo1.Clear();
                CmbStatus.SelectedIndex = -1;
                Cmbstatus1.SelectedIndex = -1;
            }
        }

        private void TxtEmpCode1_DoubleClick(object sender, EventArgs e)
        {
            if (CmbMobileProv1.Text == "")
            {
                MessageBox.Show("Select The MobileProvider" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbMobileProv1.Focus();
            }
            else
            {
                Callsearch("MobileDetails");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtEmpCode1_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbMobileProv1.Text == "")
            {
                MessageBox.Show("Select The MobileProvider" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbMobileProv1.Focus();
            }
            else
            {
                if (CmbMobileProv1.Text != "General")
                {
                    if (e.KeyCode == Keys.F1)
                    {
                        Callsearch("MobileDetails");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
        }

        private void TxtEmpCode1_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbMobileProv1.Text == "")
            {
                MessageBox.Show("Select The MobileProvider" , SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                CmbMobileProv1.Focus();
            }
            else
            {
                if (CmbMobileProv1.Text != "General")
                {
                    Callsearch("MobileDetails");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        public void AutoComplete()
        {
            dt = BL.selectMobileDetails("AutoCompeteMobileNo", "", "");
            if (dt.Rows.Count > 0)
            {
              SW.SWSetAutoCompleteTextBox(TxtMobileNo,dt);
            }
        }

        private void ChkActuals1_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkActuals1.Checked == true)
            {
                TxtLimit1.Enabled = false;
            }
            else
            {
                TxtLimit1.Enabled = true;
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtMobileNo_Validated(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (SW.ChkRepeatDataTwo("Tbl_MobileDetails", "MobileNo", TxtMobileNo.Text, "ActiveStatus", CmbStatus.Text) == false)
                {
                    MessageBox.Show("This Mobile No Already Has Assigned for Employee", SW.strCompanyName);
                    TxtMobileNo.Clear();
                }
            }
        }

        private void TxtDepartmentName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtDepartmentName_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtEmpName_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtDesignationName_KeyDown(object sender, KeyEventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtDesignationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                e.Handled = false;
            }
            else
            {
                e.Handled = true;
            }
        }

        private void TxtLimit1_Validated(object sender, EventArgs e)
        {
            double Amount = 0.00;
            dt = BL.selectMobileDetails("SelectLimVal", TxtDesignationCode.Text, TxtDesignation1.Text);
            if (dt.Rows.Count > 0)
            {
                Amount = Convert.ToDouble(dt.Rows[0]["MobileAmt"]);

                double Amount1 = 0.00;
                Amount1 = Convert.ToDouble(TxtLimit1.Text);

                if (Amount1 > Amount)
                {
                    MessageBox.Show("Amount Should Greater Than '" + Amount + "'", SW.strCompanyName);
                    TxtLimit.Text = "0.00";
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtsMobileNo.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsMobileNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtsMobileNo.Text != "")
            {
                GrdSchedule.Rows.Clear();
                DataTable selectdtData = new DataTable();
                selectdtData = BL.selectMobileDetails("TextChanged", TxtsMobileNo.Text, "");
                if (selectdtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectdtData.Rows.Count; i++)
                    {
                        GrdSchedule.Rows.Add();
                        GrdSchedule.Rows[i].Cells[0].Value = selectdtData.Rows[i]["MobileNo"].ToString();
                        GrdSchedule.Rows[i].Cells[1].Value = selectdtData.Rows[i]["EmployeeCode"].ToString();
                        GrdSchedule.Rows[i].Cells[2].Value = selectdtData.Rows[i]["EmployeeName"].ToString();
                        //GrdSchedule.Rows[i].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Department); //selectdtData.Rows[i]["DepartmentName"].ToString();
                        //GrdSchedule.Rows[i].Cells[4].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", Designation); //selectdtData.Rows[i]["DepartmentName"].ToString();
                        GrdSchedule.Rows[i].Cells[5].Value = selectdtData.Rows[i]["MobileProvider"].ToString();
                        GrdSchedule.Rows[i].Cells[6].Value = selectdtData.Rows[i]["LimitValue"].ToString();
                        GrdSchedule.Rows[i].Cells[9].Value = selectdtData.Rows[i]["EntryNo"].ToString();
                        String Department = selectdtData.Rows[i]["DepartmentCode"].ToString();
                        String Designation = selectdtData.Rows[i]["DesignationCode"].ToString();

                        DataTable dt1 = new DataTable();
                        dt1 = BL.selectMobileDetails("DepartmentName", Department, "");
                        if (dt1.Rows.Count > 0)
                        {
                            GrdSchedule.Rows[i].Cells[3].Value = dt1.Rows[0]["DepartmentName"].ToString();
                        }
                        DataTable dt2 = new DataTable();
                        dt2 = BL.selectMobileDetails("DesignationName", Designation, "");
                        if (dt2.Rows.Count > 0)
                        {
                            GrdSchedule.Rows[i].Cells[4].Value = dt2.Rows[0]["DesignationName"].ToString();
                        }
                    }
                }
            }
        }

        private void CmbStatus_Validated(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (SW.ChkRepeatDataTwo("Tbl_MobileDetails", "MobileNo", TxtMobileNo.Text, "ActiveStatus", CmbStatus.Text) == false)
                {
                    MessageBox.Show("This Mobile No Already Assigned", SW.strCompanyName);
                    TxtMobileNo.Clear();
                }
            }
        }

        private void TxtsMobileNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MobileDetailsEdit");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
            FrmV.ShowDialog(this);
        }

        private void TxtsMobileNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                Callsearch("MobileDetailsEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtsMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            Callsearch("MobileDetailsEdit");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDetails");
            FrmV.ShowDialog(this);
            e.Handled = true;
        }

        private void TxtsMobileNo_Enter(object sender, EventArgs e)
        {
            LblSHelp.Visible = true;
        }

        private void TxtsMobileNo_Leave(object sender, EventArgs e)
        {
            LblSHelp.Visible = false;
        }

        private void TxtEmpCode_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void TxtEmpCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void CmbMobileProvider_Validated(object sender, EventArgs e)
        {
            if (CmbMobileProvider.Text == "General")
            {
                CodeGen1();
            }
        }

        private void CmbMobileProvider_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (CmbMobileProvider.Text == "General")
                {
                    CodeGen1();
                    LblHelp1.Visible = false;
                }
                else
                {
                    TxtEmpCode.Clear();
                }
            }
        }

        private void CmbMobileProv1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (StrAction == "Update")
            {
                if (CmbMobileProv1.Text == "General")
                {
                    CodeGen1();
                    LblHelp1.Visible = false;
                }
                else
                {
                    TxtEmpCode1.Clear();
                }

            }
        }

        private void CmbMobileProvider_TextChanged(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    if (CmbMobileProvider.Text == "General")
            //    {
            //        CodeGen1();
            //        LblHelp1.Visible = false;
            //    }
            //}
        }

        private void CmbMobileProv1_TextChanged(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Update")
            //{
            //    if (CmbMobileProv1.Text == "General")
            //    {
            //        CodeGen1();
            //        LblHelp1.Visible = false;
            //    }
            //}
        }

      
       
    }
}
