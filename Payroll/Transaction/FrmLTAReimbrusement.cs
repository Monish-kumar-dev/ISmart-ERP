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
    public partial class FrmLTAReimbrusement : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtAllocatesch = new DataTable();
        DataTable DtData1 = new DataTable();
        string StrAction, ErrorResult;
        int IncNo;
        public FrmLTAReimbrusement()
        {
            InitializeComponent();
        }

        private void FrmLTAReimbrusement_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdReimbuse);
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWRowHeaderNo(GrdReimbuse);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                //AutoCompelete();
                Codegen();
                TxtReimbDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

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
                        // SW.SWComSearch("select distinct EmployeeCode,EmployeeName,DepartmentCode,DesignationCode from Tbl_EmployeeMaster", "ReimbMaster", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "DepartmentCode", "Department Code", "DesignationCode", "Designation Code", "", "", "", "", "", "", "", 0, "");
                       // SW.SWComSearch("  select distinct a.EmployeeCode,EmployeeName,Amount,DesignationName,DepartmentName, max(revisionno) RevisionNo,SwapCardNo  from Tbl_PayElementMapRev a,Tbl_EmployeeMaster b,Tbl_DesignationMaster c,Tbl_DepartmentMaster d Where a.EmployeeCode=b.EmployeeCode and  ElementCode='LTA' and  b.DesignationCode=c.DesignationCode and b.DepartmentCode=d.DepartmentCode and Amount >0  group by a.EmployeeCode,EmployeeName,Amount,DesignationName,DepartmentName,SwapCardNo", "ReimbMaster", "EmployeeCode", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "Amount", "LTA Amount", "DesignationName", "Designation Name", "DepartmentName", "Department Name", "RevisionNo", "Revision No", "SwapCardNo", "SwapCard No", "", 0, "");
                        SW.SWComSearch("  select distinct SwapCardNo,EmployeeName,Amount,DesignationName,DepartmentName, max(revisionno) RevisionNo  from Tbl_PayElementMapRev a,Tbl_EmployeeMaster b,Tbl_DesignationMaster c,Tbl_DepartmentMaster d Where a.EmployeeCode=b.EmployeeCode and  ElementCode='LTA' and  b.DesignationCode=c.DesignationCode and b.DepartmentCode=d.DepartmentCode and Amount >0  group by EmployeeName,Amount,DesignationName,DepartmentName,SwapCardNo", "ReimbMaster", "SwapCardNo", "EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "Amount", "LTA Amount", "DesignationName", "Designation Name", "DepartmentName", "Department Name", "RevisionNo", "Revision No", "", "", "", 0, "");
                     
                        break;

                    case "Edit":
                        SW.SWComSearch("select distinct LTAReimbrusementNo,LTAReimbrusementDate from Tbl_LTAReimbrusementhd", "Edit", "LTAReimbrusementNo", "LTAReimbrusementDate", this, "", "LTA Reimbrusement", "LTA Reimbrusement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtDepartName.Text = FrmView.ListSubVar3;
                        TxtDepCode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_Departmentmaster", "DepartmentName", TxtDepartName.Text);
                        TxtDesigName.Text = FrmView.ListSubVar2;
                        TxtDesigCode.Text = SW.SWGet_Name("DesignationCode", "Tbl_Designationmaster", "DesignationName", TxtDesigName.Text);
                        TxtCurMonReimb.Text = FrmView.ListSubVar1;
                        LtaReimbAmt();

                        //DataTable dt = new DataTable();

                        //dt = BL.selectLTAReimbrusement("LTAPending", TxtEmpCode.Text, TxtAccYr.Text);
                        //if (dt.Rows.Count > 0)
                        //{
                        //    TxtPrevImbrAmt.Text = dt.Rows[0]["cuurentReimbrusement"].ToString();
                        //}

                        //String MonNo = Convert.ToDateTime(TxtReimbDAte.Text).ToString("MM");
                        //TxtRreimbElig.Text = Math.Round((Convert.ToDouble(TxtCurMonReimb.Text) * (Convert.ToDouble(MonNo) / 12))).ToString();

                        ////TxtRreimbElig.Text = (Convert.ToDouble(TxtCurMonReimb.Text)-Convert.ToDouble(TxtPrevImbrAmt.Text)).ToString();
                        //TxtPndImbr.Text = TxtRreimbElig.Text;
                        //TxtRreimbElig.Focus();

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
                DtData.Columns.Add(new DataColumn("Description", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));


                for (int i = 0; i < GrdReimbuse.RowCount - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ReimbrusementNo"] = Convert.ToString(com);
                    DRow["BillNo"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[0].Value);
                    DRow["BillDate"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[1].Value);
                    DRow["Description"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[2].Value);
                    DRow["Amount"] = Convert.ToString(GrdReimbuse.Rows[i].Cells[3].Value);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DtAllocatesch = DtData1;
                int inc;
                String inc1 = "";
                inc1 = Convert.ToString(TxtReimb.Text).Substring(3, 3);
                inc = Convert.ToInt32(inc1);
                DtInsert = BL.LTAReimbrusement(com.ToString(), TxtReimbDAte.Text, TxtEmpCode.Text, TxtDepCode.Text, TxtDesigCode.Text, TxtRreimbElig.Text,
                    TxtComplaints.Text, inc, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                    FlagType, DtAllocate, TxtTotal.Text, TxtAccYr.Text, TxtCurMonReimb.Text, TxtPndImbr.Text, "");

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
               // GrdType.Rows.Clear();
                DataTable dt = new DataTable();
                dt = BL.selectLTAReimbrusement("FillGrid", "", "");
                //if (dt.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        GrdType.Rows.Add();
                //        GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["LTAReimbrusementNo"].ToString();
                //        GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LTAReimbrusementDate"]).ToString("dd/MM/yyyy");
                //    }
                //}
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dt;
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
                dt = BL.selectLTAReimbrusement("FillGrid1", "", "");
               
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dt;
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
                dt = BL.selectLTAReimbrusement("Max", "", "");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
                    {
                        TxtReimb.Text = "LTA" + "001";
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(dt.Rows[0]["IncNo"]) + 1;
                        TxtReimb.Text = "LTA" + Convert.ToString(String.Format("{0:D3}", IncNo));
                    }
                    TxtAccYr.Text = MdlAuto.StrAccYear;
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
                        TxtReimbDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LTAReimbruse");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LTAReimbruse");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LTAReimbruse");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LTAReimbruse");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LTAReimbruse");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LTAReimbruse");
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdReimbuse.Rows.Clear();
                    DtData1.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtEmpCode.Focus();
                    Codegen();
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
                    TxtReimbDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                        TxtReimbDAte.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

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

        private void FrmLTAReimbrusement_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmLTAReimbrusement_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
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
                dt = BL.selectLTAReimbrusement("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "");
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
                    TxtCurMonReimb.Text = dt.Rows[0]["CurYearReimbElig"].ToString();
                    TxtPndImbr.Text = dt.Rows[0]["CuurentReimbrusement"].ToString();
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
                dt = BL.selectLTAReimbrusement("SelectDt", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdReimbuse.Rows.Add();
                        GrdReimbuse.Rows[i].Cells[0].Value = dt.Rows[i]["BillNo"].ToString();
                        GrdReimbuse.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        GrdReimbuse.Rows[i].Cells[2].Value = dt.Rows[i]["Description"].ToString();
                        GrdReimbuse.Rows[i].Cells[3].Value = dt.Rows[i]["Amount"].ToString();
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
                        //FRmReimbrusement_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtReimb.Text = sps[0];
                        TxtAccYr.Text = sps[1];

                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));

                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value));

                        tabControl1.SelectedTab = Add;
                        TxtEmpCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            //FRmReimbrusement_Activated("", e);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.selectLTAReimbrusement("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "");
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
                    dt = BL.selectreimbrusement("TextChanged", TxtsReimb.Text, "");
                    if (dt.Rows.Count > 0)
                    {
                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdType.Rows.Add();
                        //    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["LTAReimbrusementNo"].ToString();
                        //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["LTAReimbrusementDate"]).ToString("dd/MM/yyyy");
                        //}
                        //GrdType.AutoGenerateColumns = false;
                        //GrdType.DataSource = dt;
                    }
                    GrdType.AutoGenerateColumns = false;
                    GrdType.DataSource = dt;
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

        private void FrmLTAReimbrusement_Activated(object sender, EventArgs e)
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
                    MdlAuto.StrDelete = "0";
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
                DataTable dt = new DataTable();
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dt;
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

        private void TxtRreimbElig_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtRreimbElig.Text, e);
        }

        private void TxtPndImbr_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPndImbr_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPrevImbrAmt_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtPrevImbrAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        public void LtaReimbAmt()
        {
            DataTable dt = new DataTable();

            dt = BL.selectLTAReimbrusement("LTAPending", TxtEmpCode.Text, TxtAccYr.Text);
            if (dt.Rows.Count > 0)
            {
                TxtPrevImbrAmt.Text = dt.Rows[0]["cuurentReimbrusement"].ToString();
            }
            string MonNo = Convert.ToDateTime(TxtReimbDAte.Text).ToString("MM");
            int MonNo1 = Convert.ToInt32(MonNo);
            if (MonNo1 == 1 || MonNo1 == 2 || MonNo1 == 3)
            {
                MonNo1 = MonNo1 + 9;
            }
            else
            {
                MonNo1 = (MonNo1 - 3);
            }
            TxtRreimbElig.Text = Math.Round((Convert.ToDouble(TxtCurMonReimb.Text) * (Convert.ToDouble(MonNo1) / 12)) - Convert.ToDouble(dt.Rows[0]["cuurentReimbrusement"])).ToString();
            //TxtRreimbElig.Text = (Convert.ToDouble(TxtCurMonReimb.Text)-Convert.ToDouble(TxtPrevImbrAmt.Text)).ToString();
            TxtPndImbr.Text = TxtRreimbElig.Text;
            TxtRreimbElig.Focus();
        }

        private void TxtReimbDAte_TextChanged(object sender, EventArgs e)
        {
            DataTable DtDate = new DataTable();
            if (!String.IsNullOrEmpty(TxtEmpCode.Text))
            {
                DtDate = BL.selectLTAReimbrusement("Date", TxtEmpCode.Text, MdlAuto.StrAccYear);
                if (DtDate.Rows.Count > 0 && !String.IsNullOrEmpty(Convert.ToString(DtDate.Rows[0]["Date"])))
                {
                    if (!String.IsNullOrEmpty(TxtReimbDAte.Text))
                    {
                        if (Convert.ToDateTime(TxtReimbDAte.Text) > Convert.ToDateTime(DtDate.Rows[0]["Date"]))
                        {
                            LtaReimbAmt();
                        }
                        else
                        {
                            MessageBox.Show("Your Last Reimbrusement Date is " + Convert.ToDateTime(DtDate.Rows[0]["Date"]).ToString("dd/MM/yyyy") + "", SW.strCompanyName);
                            TxtReimbDAte.Text = "";
                            return;
                        }
                    }
                }
                else
                {
                    if (!String.IsNullOrEmpty(TxtReimbDAte.Text))
                    {
                        LtaReimbAmt();
                    }
                }
            }
        }
    }
}
