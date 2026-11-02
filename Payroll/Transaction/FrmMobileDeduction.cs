using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMobileDeduction : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       System.Data.DataTable dt = new System.Data.DataTable(); 
        
        String StrAction, StrErrorResult;
        public FrmMobileDeduction()
        {
            InitializeComponent();
        }

        private void FrmScheduleDetails_Load(object sender, EventArgs e)
        {
            try
            {
                TxtYear.Text =DateTime.Now.ToString("yyyy");
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSchedule);
                SW.SWRowHeaderNo(GrdSchedule);
                Digit();
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                progressBar1.Visible = false;
                SW.SetFunctionalrights("HR", "Mobile Deduction");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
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

                if (StrAction == "Update")
                {
                    if (SW.ChkReverseData("The Month  '" + Convert.ToString(GrdType.CurrentRow.Cells[0].Value) + "' and Year '" + Convert.ToString(GrdType.CurrentRow.Cells[1].Value) + "' Has Been Processed ", "Tbl_salaryProcess", "PMonth", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "PYear", Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "Salary Process")==false)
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
                    SW.SetFunctionalrights("HR", "Mobile Deduction");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdSchedule.Rows.Clear();
                    StrAction = "Save";
                    FillGrid();
                    Digit();
                    TxtYear.Text = DateTime.Now.ToString("yyyy");
                    CmbMon.Enabled = true;
                    CmbMon.SelectedIndex = -1;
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

        private void InsertScheduleDetails(String Type)
        {
            try
            {
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("MobileNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                DtData.Columns.Add(new DataColumn("LimitValue", typeof(string)));
                DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
                DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));

                DtData.Columns.Add(new DataColumn("AccYear", typeof(int)));
                DtData.Columns.Add(new DataColumn("MonNo", typeof(int)));

                DtData.Columns.Add(new DataColumn("DesignationCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("DeductiomAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("MobileProvider", typeof(string)));

                DtData.Columns.Add(new DataColumn("TotalEligibleAmt", typeof(string)));
                DtData.Columns.Add(new DataColumn("TotalBillAmt", typeof(string)));
                DtData.Columns.Add(new DataColumn("TotalDeductAmt", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData.Columns.Add(new DataColumn("MonName", typeof(string)));


                for (int i = 0; i < GrdSchedule.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();

                    DRow["EmployeeCode"] = Convert.ToString(GrdSchedule.Rows[i].Cells[0].Value);
                    DRow["EmployeeName"] = Convert.ToString(GrdSchedule.Rows[i].Cells[1].Value);
                    DRow["DesignationCode"] = Convert.ToString(GrdSchedule.Rows[i].Cells[2].Value);
                    DRow["MobileNo"] = Convert.ToString(GrdSchedule.Rows[i].Cells[4].Value);
                    DRow["MobileProvider"] = Convert.ToString(GrdSchedule.Rows[i].Cells[5].Value);
                    DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow["EntryDate"] = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));

                    DRow["LimitValue"] = Convert.ToString(GrdSchedule.Rows[i].Cells[6].Value);
                    DRow["BillAmount"] = Convert.ToString(GrdSchedule.Rows[i].Cells[7].Value);
                    DRow["DeductiomAmount"] = Convert.ToString(GrdSchedule.Rows[i].Cells[8].Value);
                    DRow["Remarks"] = Convert.ToString(GrdSchedule.Rows[i].Cells[9].Value);
                    DRow["TotalEligibleAmt"] = TxtEligiAmt.Text;
                    DRow["TotalBillAmt"] = TxtBillAmt.Text;
                    DRow["TotalDeductAmt"] = TxtDeductAmt.Text;

                    DRow["AccYear"] = TxtYear.Text;
                    DRow["MonNo"] = Convert.ToInt32(CmbMon.SelectedIndex) + 1; 
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DRow["MonName"] = CmbMon.Text;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                dt = BL.MobileDeduction(Type, DtAllocate,CmbMon.Text);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdSchedule.Rows.Clear();
                    SW.SetFunctionalrights("HR", "Mobile Deduction");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    Digit();
                    TxtYear.Text = DateTime.Now.ToString("yyyy");
                    CmbMon.Enabled = true;
                    CmbMon.SelectedIndex = -1;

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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                GrdType.Rows.Clear();
                DataTable selectdtData = new DataTable();


                selectdtData = BL.selectMobileDeduction("FillGrid", "",MdlAuto.StrAccYear,"");
                if (selectdtData.Rows.Count > 0)
                {
                    for (int i = 0; i < selectdtData.Rows.Count; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[i].Cells[0].Value = selectdtData.Rows[i]["MonName"].ToString();
                        GrdType.Rows[i].Cells[1].Value = selectdtData.Rows[i]["AccYear"].ToString();
                        GrdType.Rows[i].Cells[2].Value = selectdtData.Rows[i]["TotalBillAmt"].ToString();
                        GrdType.Rows[i].Cells[3].Value = selectdtData.Rows[i]["TotalDeductAmt"].ToString();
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
                SW.SetFunctionalrights("HR", "Mobile Deduction");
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
            try
            {
                switch (_strOpt)
                {
                    case "MobileDetails":
                        SW.SWComSearch("select EmployeeCode,EmployeeName, DesignationCode,LimitValue,MobileProvider from Tbl_MobileDetails Where ActiveStatus='0'", "MobileDetails", "EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "DesignationCode", "Designation Code", "LimitValue", "Limit Value", "MobileProvider", "Mobile Provider", "", "", "", "", "", 0, "");
                        break;

                      
                    case "MobileDeduct":
                        if (TxtsEmpCode.Text == "")
                        {
                            SW.SWComSearch("select distinct MonName,AccYear, TotalBillAmt,TotalDeductAmt from Tbl_MobileDeduction where (AccYear =substring('" + MdlAuto.StrAccYear + "',1,4) or AccYear =substring('" + MdlAuto.StrAccYear + "',6,9)) ", "MobileDeduct", "MonName", "AccYear", this, "where", "Month", "Account Year", "Asc", "TotalBillAmt", "Total Bill Amount", "TotalDeductAmt", "Total Deduct Amount", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct MonName,AccYear, TotalBillAmt,TotalDeductAmt from Tbl_MobileDeduction where  EmployeeCode='" + TxtsEmpCode.Text + "' and  (AccYear =substring('" + MdlAuto.StrAccYear + "',1,4) or AccYear =substring('" + MdlAuto.StrAccYear + "',6,9))   ", "MobileDeduct", "MonName", "AccYear", this, "where", "Month", "Account Year", "Asc", "TotalBillAmt", "Total Bill Amount", "TotalDeductAmt", "Total Deduct Amount", "", "", "", "", "", "", "", 0, "");
                        }
                        break;


                    case "MobileEmp":
                        if (TxtSMonth.Text == "")
                        {
                            SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_MobileDeduction where (AccYear =substring('" + MdlAuto.StrAccYear + "',1,4) or AccYear =substring('" + MdlAuto.StrAccYear + "',6,9)) ", "MobileEmp", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_MobileDeduction where MonName='" + TxtSMonth.Text + "' and  (AccYear=substring('" + MdlAuto.StrAccYear + "',1,4) or AccYear =substring('" + MdlAuto.StrAccYear + "',6,9))", "MobileEmp", "EmployeeCode", "EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "MobileDetails":
                        int RowCount = GrdSchedule.RowCount;
                        if ((GrdSchedule.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdSchedule, FrmView.listvar, 1))
                            {
                                RowCount = GrdSchedule.RowCount;
                                GrdSchedule.Rows.Add();
                                GrdSchedule.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdSchedule.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdSchedule.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdSchedule.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", FrmView.ListSubVar1); //FrmView.ListSubVar1;
                                GrdSchedule.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GrdSchedule.Rows[RowCount].Cells[6].Selected = true;
                                GrdSchedule.CurrentCell = GrdSchedule.Rows[RowCount].Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("This Employee Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSchedule, FrmView.listvar, 1))
                            {
                                RowCount = GrdSchedule.RowCount;
                                GrdSchedule.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdSchedule.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdSchedule.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;

                                GrdSchedule.CurrentRow.Cells[3].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", FrmView.ListSubVar1); //FrmView.ListSubVar1;

                                GrdSchedule.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                GrdSchedule.CurrentRow.Cells[6].Selected = true;
                                GrdSchedule.CurrentCell = GrdSchedule.CurrentRow.Cells[6];
                            }
                            else
                            {
                                MessageBox.Show("This Employee Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "MobileDeduct":
                        TxtSMonth.Text = FrmView.listvar;
                        TxtSYear.Text = FrmView.ListSubVar;
                        break;
                    case "MobileEmp":
                        TxtsEmpCode.Text = FrmView.listvar;
                        Txtsempname.Text = FrmView.ListSubVar;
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

        private void GrdSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSchedule, 0, 13);
                }

                if (e.KeyCode == Keys.F1)
                {
                    if (GrdSchedule.CurrentCell.ColumnIndex == 0)
                    {
                       
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSchedule);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSchedule.Rows.Insert(GrdSchedule.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdSchedule);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdSchedule.CurrentCell.ColumnIndex == 1)
                    {
                        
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

        private void GrdSchedule_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSchedule.CurrentCell.ColumnIndex == 1)
                {
                   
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (txtfileupload.Text != "")
                {
                    dt = BL.selectMobileDeduction("Process", CmbMon.Text, TxtYear.Text,"");
                    GrdSchedule.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSchedule.Rows.Add();
                            GrdSchedule.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                            GrdSchedule.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();

                            DataTable dt1=new DataTable();
                            dt1 = BL.selectMobileDeduction("DesignationCode", dt.Rows[i]["EmployeeCode"].ToString(), TxtYear.Text,"");
                            if (dt1.Rows.Count > 0)
                            {
                                GrdSchedule.Rows[i].Cells[2].Value = dt1.Rows[0]["DesignationCode"].ToString();

                                GrdSchedule.Rows[i].Cells[3].Value = dt1.Rows[0]["DesignationName"].ToString();//SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "Designationcode", GrdSchedule.Rows[i].Cells[2].Value.ToString());//dt.Rows[i]["DesignationName"].ToString();
                            }

                            GrdSchedule.Rows[i].Cells[4].Value = dt.Rows[i]["MobileNo"].ToString();
                            GrdSchedule.Rows[i].Cells[5].Value = dt.Rows[i]["MobileProvider"].ToString();
                            GrdSchedule.Rows[i].Cells[6].Value = dt.Rows[i]["LimitValue"].ToString();
                            GrdSchedule.Rows[i].Cells[7].Value = dt.Rows[i]["TotalCharges"].ToString();
                        }
                    }

                    DataTable dt5 = new DataTable();
                    dt5 = BL.selectMobileDeduction("MobileNoNotinMobileDetails", CmbMon.Text, TxtYear.Text,"");
                   // ComboBox cmb = new ComboBox();
                    ListBox list = new ListBox();
                   // cmb.Items.Clear();
                    int j ;
                    if (dt5.Rows.Count > 0)
                    {
                        if (dt5.Rows[0]["AirtlNumber"].ToString() == "0")
                        {

                        }
                        else
                        {
                            string MobNo = "", MobNo1 = "";
                            for (j = 0; j < dt5.Rows.Count; j++)
                            {
                                MobNo = dt5.Rows[j]["AirtlNumber"].ToString();
                                if (MobNo1 == "")
                                {
                                    MobNo1 = MobNo;
                                }
                                else
                                {
                                    MobNo1 = MobNo1 + ',' + MobNo;
                                }
                            }

                            if (MobNo1 != "")
                            {
                                MessageBox.Show("This Mobile No." + MobNo1 + " Is Not In Excel : ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Pls Browse and Upload The File",SW.strCompanyName);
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

        private void GrdSchedule_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                double totalELig = 0, totalDeduc = 0, totalBill = 0;
                for (int i = 0; i < GrdSchedule.Rows.Count; i++)
                {
                    double EligiAmt = 0.00, BillAmt = 0.00, DeuducAmt = 0.00;
                    EligiAmt = Convert.ToDouble(GrdSchedule.Rows[i].Cells[6].Value);

                    BillAmt = Convert.ToDouble(GrdSchedule.Rows[i].Cells[7].Value);
                    DeuducAmt = Convert.ToDouble((BillAmt - EligiAmt));
                    if (DeuducAmt > 0)
                    {
                        GrdSchedule.Rows[i].Cells[8].Value = DeuducAmt;
                    }
                    else
                    {
                        GrdSchedule.Rows[i].Cells[8].Value = 0;
                    }
                    totalELig = totalELig + EligiAmt;
                    TxtEligiAmt.Text = Convert.ToDouble(totalELig).ToString();

                    totalBill = totalBill + BillAmt;
                    TxtBillAmt.Text = Convert.ToDouble(totalBill).ToString();

                    totalDeduc = totalDeduc + Convert.ToDouble(GrdSchedule.Rows[i].Cells[8].Value);
                    TxtDeductAmt.Text = Convert.ToDouble(totalDeduc).ToString();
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

        public void DisplayDtTable(String Type, String Mon, String Year)
        {
            try
            {
                Mon = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                Year = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                dt = BL.selectMobileDeduction("SelectDt", Mon, Year,"");
                if (dt.Rows.Count > 0)
                {
                    GrdSchedule.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSchedule.Rows.Add();
                        GrdSchedule.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdSchedule.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                        GrdSchedule.Rows[i].Cells[2].Value = dt.Rows[i]["DesignationCode"].ToString();
                        GrdSchedule.Rows[i].Cells[3].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", GrdSchedule.Rows[i].Cells[2].Value.ToString()); // dt.Rows[i]["DesignationCode"].ToString();
                        GrdSchedule.Rows[i].Cells[4].Value = dt.Rows[i]["MobileNo"].ToString();
                        GrdSchedule.Rows[i].Cells[5].Value = dt.Rows[i]["MobileProvider"].ToString();
                        GrdSchedule.Rows[i].Cells[6].Value = dt.Rows[i]["LimitValue"].ToString();
                        GrdSchedule.Rows[i].Cells[7].Value = dt.Rows[i]["BillAmount"].ToString();
                        GrdSchedule.Rows[i].Cells[8].Value = dt.Rows[i]["DeductiomAmount"].ToString();
                        GrdSchedule.Rows[i].Cells[9].Value = dt.Rows[i]["Remarks"].ToString();
                    }
                    TxtDeductAmt.Text = dt.Rows[0]["TotalEligibleAmt"].ToString();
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

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        //if (SW.ChkReverseData("The Month  '" + Convert.ToString(GrdType.CurrentRow.Cells[0].Value) + "' and Year '" + Convert.ToString(GrdType.CurrentRow.Cells[1].Value) + "' Has Been Processed ", "Tbl_salaryProcess", "PMonth", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "PYear", Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "Salary Process"))
                        //{
                           // FrmMobileDeduction_Activated("", e);
                            SW.SetFunctionalrights("HR", "Mobile Deduction");
                            StrAction = "Update";
                            CmbMon.Text = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                            TxtYear.Text = Convert.ToString(GrdType.CurrentRow.Cells[1].Value);
                            DisplayDtTable("SelectDt", "", "");
                            TxtBillAmt.Text = Convert.ToString(GrdType.CurrentRow.Cells[2].Value);
                            TxtDeductAmt.Text = Convert.ToString(GrdType.CurrentRow.Cells[3].Value);
                            tabCtrlMobDeduc.SelectedTab = Add;
                            SW.SWFormButtonStatus(this, "Update");
                            CmbMon.Enabled = false;
                       // }
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        //FrmMobileDeduction_Activated("", e);
                        SW.SetFunctionalrights("HR", "Mobile Deduction");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("The Month '" + Convert.ToString(GrdType.CurrentRow.Cells[0].Value) + "' and Year '" + Convert.ToString(GrdType.CurrentRow.Cells[1].Value) + "' Has Been Processed ", "Tbl_salaryProcess", "PMonth", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "PYear", Convert.ToString(GrdType.CurrentRow.Cells[1].Value), "Salary Process"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.selectMobileDeduction("Delete", Convert.ToString((GrdType.CurrentRow.Cells[0].Value)), Convert.ToString((GrdType.CurrentRow.Cells[1].Value)),"");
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
                            }
                        }
                        FillGrid();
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

        private void tabCtrlMobDeduc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabCtrlMobDeduc.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdSchedule.Rows.Clear();
                    Digit();
                    CmbMon.Enabled = true;
                    CmbMon.SelectedIndex = -1;
                    TxtYear.Text = DateTime.Now.ToString("yyyy");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        GrdSchedule.Rows.Clear();
                        FillGrid();
                        Digit();
                        CmbMon.Enabled  =true;
                        CmbMon.SelectedIndex = -1;
                        TxtYear.Text = DateTime.Now.ToString("yyyy");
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

        public void Digit()
        {
            TxtDeductAmt.Text ="0.00";
            TxtBillAmt.Text = "0.00";
            TxtEligiAmt.Text = "0.00";
        }

        private void FrmMobileDeduction_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Mobile Deduction", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Mobile Deduction", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSMonth_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MobileDeduct");
                FrmView frmv = new FrmView(this, "MobileDeduction");
                frmv.ShowDialog();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSMonth_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {
                    Callsearch("MobileDeduct");
                    FrmView frmv = new FrmView(this, "MobileDeduction");
                    frmv.ShowDialog();
                    e.Handled = true;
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

        private void TxtSMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MobileDeduct");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDeduction");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);

        }

        private void TxtSMonth_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSMonth.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataTable selectdtData = new DataTable();
                    selectdtData = BL.selectMobileDeduction("selectMonth", TxtSMonth.Text, TxtYear.Text,"");
                   if (selectdtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectdtData.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = selectdtData.Rows[i]["MonName"].ToString();
                            GrdType.Rows[i].Cells[1].Value = selectdtData.Rows[i]["AccYear"].ToString();
                            GrdType.Rows[i].Cells[2].Value = selectdtData.Rows[i]["TotalBillAmt"].ToString();
                            GrdType.Rows[i].Cells[3].Value = selectdtData.Rows[i]["TotalDeductAmt"].ToString();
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

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbMon.Text != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        var excelApp = new Excel.Application();
                        excelApp.Visible = true;
                        txtfileupload.Text = file;
                        excelApp.Workbooks.Open(txtfileupload.Text);
                    }
                }
                else
                {
                    MessageBox.Show("Select Month",SW.strCompanyName);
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

        private void TxtSYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text != "&Submit")
            {
                e.Handled = true;
            }
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text != "&Submit")
            {
                e.Handled = true;
            }
        }
        public void importdatafromexcel(string excelfilepath)
        {
            
            string ssqltabletemp = "Tbl_TempFileUpload";
            //string myexceldataquery = "select SINo,Account,airtelnumber,Onetimecharges,Monthlycharges,CallCharges,Vas,Mobileinternetusage,roaming,discount,Taxes,totalCharges,'" + CmbMon.Text + "','" + TxtYear.Text + "'  from [Sheet1$]";
            string myexceldataquery = "select * from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();  
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                //OleDbCommand oledbcmd = new OleDbCommand(myexceldataquery, oledbconn);
                //oledbconn.Open();
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
               // OleDbDataReader dr = oledbcmd.ExecuteReader();
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);
                //while (dr.Read())
                //{
                //    bulkcopy.WriteToServer(dr);
                //}

                oledbconn.Close();
                sqlconn.Close();

                System.Data.DataTable dt = new System.Data.DataTable();
                dt = BL.selectMobileDeduction("Upload",CmbMon.Text,TxtYear.Text,"");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            try
            {
                if (txtfileupload.Text == "")
                {
                    MessageBox.Show("Pls Browse the File to Upload", SW.strCompanyName);
                    progressBar1.Visible = true;
                }
                else
                {
                    importdatafromexcel(txtfileupload.Text);
                    progressBar1.Value = 0;
                    progressBar1.Visible = true;
                    progressBar1.Maximum = 10000;
                    progressBar1.Step = 1;
                    for (int j = 0; j < 10000; j++)
                    {
                        progressBar1.PerformStep();
                    }
                    MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                    progressBar1.Visible = false;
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

        private void txtfileupload_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtfileupload_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void LblSElementCode_Click(object sender, EventArgs e)
        {

        }

        private void LblEleHlp_Click(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSMonth.Clear();
                TxtSYear.Clear();
                TxtsEmpCode.Clear();
                Txtsempname.Clear();
                FillGrid();
                TxtSMonth.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSchedule_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSchedule_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrpMob.Visible = false;
            GrdType.Visible = false;
            GrpPro.Visible = true;
            GrdMbDuction.Visible = true;
            DataTable DTData = new DataTable();
            DTData.Rows.Clear();
            GrdMbDuction.Rows.Count = 1;
            if(TxtsEmpCode.Text!="" && TxtSMonth.Text=="")
            {
             DTData=BL.selectMobileDeduction("Process1","",MdlAuto.StrAccYear,TxtsEmpCode.Text);
            }
            else if(TxtsEmpCode.Text=="" && TxtSMonth.Text!="")
            {
              DTData=BL.selectMobileDeduction("Process2",TxtSMonth.Text,TxtYear.Text,"");
            }
            else if(TxtsEmpCode.Text!="" && TxtSMonth.Text!="")
            {
             DTData=BL.selectMobileDeduction("Process3",TxtSMonth.Text,TxtYear.Text,TxtsEmpCode.Text);
            }
            else if (TxtsEmpCode.Text == "" && TxtSMonth.Text == "")
            {
             DTData = BL.selectMobileDeduction("Process4","", MdlAuto.StrAccYear,"");
            }
           
            
            if (DTData.Rows.Count > 0)
            {
                for (int a = 0; a < DTData.Rows.Count; a++)
                {
                    GrdMbDuction.Rows.Add();
                    GrdMbDuction[a + 1, 1] = DTData.Rows[a]["MonName"].ToString();
                    GrdMbDuction[a + 1, 2] = DTData.Rows[a]["AccYear"].ToString();
                    GrdMbDuction[a + 1, 3] = DTData.Rows[a]["EmployeeCode"].ToString();
                    GrdMbDuction[a + 1, 4] = DTData.Rows[a]["EmployeeName"].ToString();
                    GrdMbDuction[a + 1, 5] = DTData.Rows[a]["DesignationCode"].ToString();
                    GrdMbDuction[a + 1, 6] = DTData.Rows[a]["MobileNo"].ToString();
                    GrdMbDuction[a + 1, 7] = DTData.Rows[a]["MobileProvider"].ToString();
                    GrdMbDuction[a + 1, 8] = DTData.Rows[a]["LimitValue"].ToString();
                    GrdMbDuction[a + 1, 9] = DTData.Rows[a]["BillAmount"].ToString();
                    GrdMbDuction[a + 1, 10] = DTData.Rows[a]["DeductiomAmount"].ToString();
                    GrdMbDuction[a + 1, 11] = DTData.Rows[a]["Remarks"].ToString();
               }
                SW.SWRowHeaderNocomp(GrdMbDuction);
            }
            else
            {
                MessageBox.Show("Records Not Found", SW.strCompanyName, MessageBoxButtons.OK);
            }

        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {
           
           
        }

        private void TxtsEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MobileEmp");
                FrmView frmv = new FrmView(this, "MobileDeduction");
                frmv.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {
                    Callsearch("MobileEmp");
                    FrmView frmv = new FrmView(this, "MobileDeduction");
                    frmv.ShowDialog();
                    e.Handled = true;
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

        private void TxtsEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MobileEmp");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MobileDeduction");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtsEmpCode_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtsEmpCode_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtSMonth_Enter(object sender, EventArgs e)
        {
            LblEleHlp.Visible = true;

        }

        private void TxtSMonth_Leave(object sender, EventArgs e)
        {
            LblEleHlp.Visible = false;
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            GrpPro.Visible = false;
            GrdMbDuction.Visible = false;
            GrpMob.Visible = true;
            GrdType.Visible = true;
            TxtSMonth.Clear();
            TxtsEmpCode.Clear();
            TxtSYear.Clear();
            Txtsempname.Clear();
            GrdMbDuction.Rows.Count = 1;
            FillGrid();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdMbDuction.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
    }
}
