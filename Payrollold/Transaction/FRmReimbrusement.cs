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
    public partial class FRmReimbrusement : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtAllocatesch = new DataTable();
        DataTable DtData1 = new DataTable();
        string StrAction, ErrorResult;
        int IncNo;
        public FRmReimbrusement()
        {
            InitializeComponent();
        }

        private void FRmReimbrusement_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdReimbuse);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWRowHeaderNo(GrdReimbuse);
                SW.SetFunctionalrights("HR", "Reimbursement Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                //AutoCompelete();
                Codegen();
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
                    case "ReimbMaster":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName,DepartmentCode,DesignationCode from Tbl_EmployeeMaster", "ReimbMaster", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "DepartmentCode", "Department Code", "DesignationCode", "Designation Code", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Edit":
                        SW.SWComSearch("select distinct ReimbrusementNo,ReimbrusementDate from Tbl_Reimbrusementhd", "Edit", "ReimbrusementNo", "ReimbrusementDate", this, "", "Reimbrusement No", "Reimbrusement Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "ReimbMaster":
                        TxtEmpCode.Text = FrmView.listvar;
                        TxtEmpName.Text = FrmView.ListSubVar;
                        TxtDepCode.Text = FrmView.ListSubVar1;
                        TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_Departmentmaster", "DepartmentCode", TxtDepCode.Text);
                        TxtDesigCode.Text = FrmView.ListSubVar2;
                        TxtDesigName.Text = SW.SWGet_Name("DesignationName", "Tbl_Designationmaster", "DesignationCode", TxtDesigCode.Text);
                        TxtCurMonReimb.Text = "15000";

                  
                        DataTable dt= new DataTable();

                        dt = BL.selectreimbrusement1("Select", TxtEmpCode.Text, TxtAccYr.Text);
                        if (dt.Rows.Count >= 0)
                        {
                            int monno;
                            if (dt.Rows.Count > 0)
                            {
                                monno = Convert.ToInt32(dt.Rows[0]["monthno"]);
                            }
                            else
                            {
                                monno = 0;
                            }                              
                            DateTime dtd =Convert.ToDateTime(TxtReimbDAte.Text);
                            int monno1 = dtd.Month;
                            if (monno1 >= 4 && monno1 <= 12)
                            {
                                if (monno1 == 4)
                                {
                                    monno1 = 1;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "1250.00";
                                    }
                                    else
                                    {
                                        TxtRreimbElig.Text = "0.00";
                                    }
                                }
                                if (monno1 == 5)
                                {
                                    monno1 = 2;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "2500.00";
                                    }
                                    else
                                    {
                                        int secmonth = monno1 - monno;
                                        if (secmonth == 1)
                                        {
                                            TxtRreimbElig.Text = "1250.00";
                                        }
                                    }
                                }
                                if (monno1 == 6)
                                {
                                    monno1 = 3;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "3750.00";
                                    }
                                    else
                                    {

                                        int thrdmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (thrdmonth * 1250).ToString();
                                    }
                                }

                                if (monno1 == 7)
                                {
                                    monno1 = 4;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "5000.00";
                                    }
                                    else
                                    {
                                        int fourthmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (fourthmonth * 1250).ToString();
                                    }
                                }
                                if (monno1 == 8)
                                {
                                    monno1 = 5;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "6250.00";
                                    }
                                    else
                                    {
                                        int fifthmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (fifthmonth * 1250).ToString();
                                    }
                                }
                                if (monno1 == 9)
                                {
                                    monno1 = 6;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "7500.00";
                                    }
                                    else
                                    {
                                        int sixmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (sixmonth * 1250).ToString();
                                    }
                                }
                                if (monno1 == 10)
                                {
                                    monno1 = 7;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "8750.00";
                                    }
                                    else
                                    {
                                        int sevenmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (sevenmonth * 1250).ToString();
                                    }
                                }
                                if (monno1 == 11)
                                {
                                    monno1 = 8;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "10000.00";
                                    }
                                    else
                                    {
                                        int eightmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (eightmonth * 1250).ToString();
                                    }
                                }

                                if (monno1 == 12)
                                {
                                    monno1 = 9;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "11250.00";
                                    }
                                    else
                                    {
                                        int ninemonth = monno1 - monno;
                                        TxtRreimbElig.Text = (ninemonth * 1250).ToString();
                                    }
                                }
                            }
                            else
                            {
                                if (monno1 == 1)
                                {
                                    monno1 = 10;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "12500.00";
                                    }
                                    else
                                    {
                                        int tenmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (tenmonth * 1250).ToString();
                                    }
                                }
                                if (monno1 == 2)
                                {
                                    monno1 = 11;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "13750.00";
                                    }
                                    else
                                    {
                                        int elevenmonth = monno1 - monno;
                                        TxtRreimbElig.Text = (elevenmonth * 1250).ToString();
                                    }
                                }

                                if (monno1 == 3)
                                {
                                    monno1 = 12;
                                    if (monno == 0)
                                    {
                                        TxtRreimbElig.Text = "15000.00";
                                    }
                                    else
                                    {
                                        int Twelvemonth = monno1 - monno;
                                        TxtRreimbElig.Text = (Twelvemonth * 1250).ToString();
                                    }
                                }
                            }
                            TxtPrevImbrAmt.Text = (monno * 1250).ToString();
                          //  TxtPndImbr.Text = TxtRreimbElig.Text;
                        }
                        DataTable ReimAmt = new DataTable();
                        ReimAmt = BL.selectreimbrusement("ReimbrusemntInitial", MdlAuto.StrAccYear, "");
                        if (ReimAmt.Rows.Count > 0)
                        {
                            TxtPrevImbrAmt.Text = ReimAmt.Rows[0]["ReimbrusedAmt"].ToString();
                        }
                        TxtRreimbElig.Focus();
                        break;

                    case "Edit":
                        TxtsReimb.Text = FrmView.listvar;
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

        private void InsertTable(string FlagType)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Codegen();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtReimb.Text + "/" + TxtAccYr.Text;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ReimbrusementNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("BillDate", typeof(string)));
                DtData.Columns.Add(new DataColumn("PharmacyName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData.Columns.Add(new DataColumn("Pertaining", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));


                for (int i = 0; i < GrdReimbuse.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ReimbrusementNo"] = Convert.ToString(com);
                    DRow["BillNo"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[0].Value);
                    DRow["BillDate"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[1].Value);
                    DRow["PharmacyName"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[2].Value);
                    DRow["Amount"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[3].Value);
                    DRow["Pertaining"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[4].Value);
                    DRow["SINo"] = Convert.ToInt32(i + 1);

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DtAllocatesch = DtData1;
                int inc;
                String inc1 = "";
                inc1 = Convert.ToString(TxtReimb.Text).Substring(2, 3);
                inc = Convert.ToInt32(inc1);
                DtInsert = BL.Reimbrusement(com.ToString(), TxtReimbDAte.Text, TxtEmpCode.Text, TxtDepCode.Text, TxtDesigCode.Text, TxtRreimbElig.Text,
                    TxtDrNmae.Text, TxtDrAddr.Text, TxtRegNo.Text, TxtComplaints.Text, inc, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                    FlagType, DtAllocate, TxtTotal.Text, TxtAccYr.Text,TxtCurMonReimb.Text,TxtPndImbr.Text,"",TxtPrevImbrAmt.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdReimbuse.Rows.Clear();
                    DtData1.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid();
                    Codegen();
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


        private void FillGrid()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.selectreimbrusement("FillGrid", "","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdType.AutoGenerateColumns = false;
                        GrdType.DataSource = dt;
                        SW.SWRowHeaderNo(GrdType);

                        //GrdType.Rows.Add();
                        //GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["ReimbrusementNo"].ToString();
                        //GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["ReimbrusementDate"]).ToString("dd/MM/yyyy");
                        //GrdReimbuse.Rows[i].Cells[2].Value = dt.Rows[i]["SupCode"].ToString();
                        //GrdReimbuse.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                        //GrdReimbuse.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
                        //GrdReimbuse.Rows[i].Cells[5].Value = dt.Rows[i]["LocationName"].ToString();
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


        private void FillGrid1()
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.selectreimbrusement("ShowAll", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdType.AutoGenerateColumns = false;
                        GrdType.DataSource = dt;
                        SW.SWRowHeaderNo(GrdType);
 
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

        public void Codegen()
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.selectreimbrusement("Max", "","");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
                    {
                        TxtReimb.Text = "MR" + "001";
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(dt.Rows[0]["IncNo"]) + 1;
                        TxtReimb.Text = "MR" + Convert.ToString(String.Format("{0:D3}", IncNo));
                    }
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                    TxtReimbDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void TxtEmpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ReimbMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reimbruse");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReimbMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reimbruse");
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

        private void TxtEmpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReimbMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reimbruse");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsReimb_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Edit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reimbruse");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsReimb_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Edit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reimbruse");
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

        private void TxtsReimb_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Edit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reimbruse");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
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
                    SW.SetFunctionalrights("HR", "Reimbursement Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdReimbuse.Rows.Clear();
                    DtData1.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtEmpCode.Focus();
                    Codegen();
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
                    GrdReimbuse.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    Codegen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdReimbuse.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        Codegen();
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

        private void FRmReimbrusement_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FRmReimbrusement_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("HR", "Reimbursement Details");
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

        public void DisplayHeaderTable(String rembno)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.selectreimbrusement("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"");
                if (dt.Rows.Count > 0)
                {
                    TxtEmpCode.Text = dt.Rows[0]["EmployeeCode"].ToString();
                    TxtEmpName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpCode.Text);
                    TxtDepCode.Text = dt.Rows[0]["DepartmentCode"].ToString();
                    TxtDesigCode.Text = dt.Rows[0]["DesignationCode"].ToString();
                    TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_Departmentmaster", "DepartmentCode", TxtDepCode.Text);
                    TxtDesigName.Text = SW.SWGet_Name("DesignationName", "Tbl_Designationmaster", "DesignationCode", TxtDesigCode.Text);
                    TxtRreimbElig.Text = dt.Rows[0]["ReimbEligibility"].ToString();
                    TxtTotal.Text = dt.Rows[0]["Total"].ToString();
                    TxtComplaints.Text = dt.Rows[0]["Complaints"].ToString();
                    TxtDrAddr.Text = dt.Rows[0]["DrAddress"].ToString();
                    TxtDrNmae.Text = dt.Rows[0]["DrName"].ToString();
                    TxtRegNo.Text = dt.Rows[0]["RegisterNo"].ToString();
                    TxtCurMonReimb.Text = dt.Rows[0]["CurYearReimbElig"].ToString();
                    TxtPndImbr.Text = dt.Rows[0]["CuurentReimbrusement"].ToString();
                    TxtPrevImbrAmt.Text = dt.Rows[0]["ReimbrusedAmt"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String rembno)
        {
            try
            {
                DataTable dt = new DataTable();
                GrdReimbuse.Rows.Clear();
                dt = BL.selectreimbrusement("SelectDt", Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdReimbuse.Rows.Add();
                        GrdReimbuse.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                        GrdReimbuse.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        GrdReimbuse.Rows[i].Cells[2].Value = dt.Rows[i]["PharmacyName"].ToString();
                        GrdReimbuse.Rows[i].Cells[3].Value = dt.Rows[i]["Amount"].ToString();
                        GrdReimbuse.Rows[i].Cells[4].Value = dt.Rows[i]["Pertaining"].ToString();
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
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 2)
                    {
                         FRmReimbrusement_Activated("", e);
                         SW.SetFunctionalrights("HR", "Reimbursement Details");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtReimb.Text = sps[0];
                        TxtAccYr.Text = sps[1];
                        
                        //txtSuppCode.Text = Convert.ToString(GridSupplierPO.CurrentRow.Cells[2].Value);
                        //TxtSuppName.Text = Convert.ToString(GridSupplierPO.CurrentRow.Cells[3].Value);

                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));

                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));

                        tabControl1.SelectedTab = Add;
                        TxtEmpCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("HR", "Reimbursement Details");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            FRmReimbrusement_Activated("", e);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.selectreimbrusement("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtsReimb.Clear();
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

        private void GrdReimbuse_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdReimbuse);
        }

        private void GrdReimbuse_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdReimbuse);
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void Dtp_ValueChanged(object sender, EventArgs e)
        {
            TxtReimbDAte.Text = Convert.ToDateTime(Dtp.Text).ToString("dd/MM/yyyy");
        }

        private void TxtsReimb_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtsReimb.Text != "")
                {
                    //GrdType.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.selectreimbrusement("TextChanged", TxtsReimb.Text,"");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdType.AutoGenerateColumns = false;
                            GrdType.DataSource = dt;
                            SW.SWRowHeaderNo(GrdType);

                            //GrdType.Rows.Add();
                            //GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["ReimbrusementNo"].ToString();
                            //GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["ReimbrusementDate"]).ToString("dd/MM/yyyy");
                            //GrdReimbuse.Rows[i].Cells[2].Value = dt.Rows[i]["SupCode"].ToString();
                            //GrdReimbuse.Rows[i].Cells[3].Value = dt.Rows[i]["PartyName"].ToString();
                            //GrdReimbuse.Rows[i].Cells[4].Value = dt.Rows[i]["LocationCode"].ToString();
                            //GrdReimbuse.Rows[i].Cells[5].Value = dt.Rows[i]["LocationName"].ToString();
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

        private void TxtsReimb_Enter(object sender, EventArgs e)
        {
            F1Help1.Visible = true;
        }

        private void TxtsReimb_Leave(object sender, EventArgs e)
        {
            F1Help1.Visible = false;
        }

        private void TxtEmpCode_Enter(object sender, EventArgs e)
        {
            F1Help.Visible = true;
        }

        private void TxtEmpCode_Leave(object sender, EventArgs e)
        {
            F1Help.Visible = false;
        }

        private void TxtReimb_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYr_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYr_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtReimb_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEmpName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDesigName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDesigName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtReimbDAte_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdReimbuse_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                double total = 0.00;
                for (int i = 0; i < GrdReimbuse.Rows.Count - 1; i++)
                {
                    total = total + Convert.ToDouble(GrdReimbuse.Rows[i].Cells[3].Value);
                    TxtTotal.Text = Convert.ToDouble(total).ToString();
                }
                if (TxtTotal.Text != "")
                {
                    if (Convert.ToDouble(TxtTotal.Text) > Convert.ToDouble(TxtRreimbElig.Text))
                    {
                        TxtPndImbr.Text = TxtRreimbElig.Text;
                    }
                    else
                    {
                        TxtPndImbr.Text = TxtTotal.Text;
                    }
                }

                LblDelRow.Visible = true;
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReimbuse_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                double total = 0.00;
                for (int i = 0; i < GrdReimbuse.Rows.Count - 1; i++)
                {
                    total = total + Convert.ToDouble(GrdReimbuse.Rows[i].Cells[3].Value);
                    TxtTotal.Text = Convert.ToDouble(total).ToString();
                }
                if (TxtTotal.Text != "")
                {
                    if (Convert.ToDouble(TxtTotal.Text) > Convert.ToDouble(TxtRreimbElig.Text))
                    {
                        TxtPndImbr.Text = TxtRreimbElig.Text;
                    }
                    else
                    {
                        TxtPndImbr.Text = TxtTotal.Text;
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

        private void FRmReimbrusement_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
               // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Invoice", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Invoice", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReimbuse_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdReimbuse.Rows.Insert(GrdReimbuse.CurrentRow.Index, DataGrid);
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdReimbuse);
            }
            SW.SWRowHeaderNo(GrdReimbuse);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtsReimb.Clear();
                FillGrid1();
                TxtsReimb.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReimbDAte_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtReimbDAte);
                    }
                    else
                    {
                        e.Handled = false;
                    }
                }
                //else
                //{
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

        private void TxtRreimbElig_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtRreimbElig.Text,e);
        }
    }
}
