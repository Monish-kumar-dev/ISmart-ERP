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
    public partial class FrmVppPayaple : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IncNo;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();

        public FrmVppPayaple()
        {
            InitializeComponent();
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

        private void FrmVppPayaple_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Bonus Details");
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

        private void FrmVppPayaple_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmVppPayaple_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Bonus Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdVppPayable.Rows.Count = 1;
                    GrdVppPayable.Rows.Count = 2;
                    GrdLTA.Rows.Count = 1;
                    GrdLTA.Rows.Count = 2;
                    GrdMedical.Rows.Count = 1;
                    GrdMedical.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP5.Enabled = true;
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_VppEligibleHd", "IncNo", "", "", "", "");
            TxtTranNo.Text = "VPP" + Convert.ToString(String.Format("{0:D3}", IncNo));
            TxtTranDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbAccYear.Text = MdlAuto.StrAccYear;
            //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
        }

        private void InsertTable(string FlagType)
        {
            try
            {
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtData2 = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                DataTable DtAllocate2 = new DataTable();
                string com = TxtTranNo.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                DtData.Columns.Add(new DataColumn("DesignationName", typeof(string)));
                DtData.Columns.Add(new DataColumn("DepartmentName", typeof(string)));
                DtData.Columns.Add(new DataColumn("VppEligible", typeof(string)));
                DtData.Columns.Add(new DataColumn("VppPercentage", typeof(string)));
                DtData.Columns.Add(new DataColumn("VppPayable", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("DesignationName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("DepartmentName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("LTAEligibleAmt", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReimbruseAmt", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Taxable", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NonTaxable", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Payable", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DataRow DRow2 = null;
                DtData2.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("DesignationName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("DepartmentName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MedicalEligibleAmt", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReimbruseAmt", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Taxable", typeof(string)));
                DtData2.Columns.Add(new DataColumn("NonTaxable", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Payable", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 1; i < GrdVppPayable.Rows.Count; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["TransactionNo"] = Convert.ToString(com);
                    DRow["EmployeeCode"] = Convert.ToString(GrdVppPayable[i, 1]);
                    DRow["EmployeeName"] = Convert.ToString(GrdVppPayable[i, 2]);
                    DRow["DesignationName"] = Convert.ToString(GrdVppPayable[i, 3]);
                    DRow["DepartmentName"] = Convert.ToString(GrdVppPayable[i, 4]);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    if (!String.IsNullOrEmpty(Convert.ToString(GrdVppPayable[i, 5])) && !String.IsNullOrEmpty(Convert.ToString(GrdVppPayable[i, 6])) && !String.IsNullOrEmpty(Convert.ToString(GrdVppPayable[i, 7])))
                    {
                        DRow["VppEligible"] = Convert.ToString(GrdVppPayable[i, 5]);
                        DRow["VppPercentage"] = Convert.ToString(GrdVppPayable[i, 6]);
                        DRow["VppPayable"] = Convert.ToString(GrdVppPayable[i, 7]);
                        DtData.Rows.Add(DRow);
                    }
                }
                if (CmbPayable.Text == "LTA")
                {
                    for (int i = 1; i < GrdLTA.Rows.Count; i++)
                    {
                        DRow1 = DtData1.NewRow();
                        DRow1["TransactionNo"] = Convert.ToString(com);
                        DRow1["EmployeeCode"] = Convert.ToString(GrdLTA[i, 1]);
                        DRow1["EmployeeName"] = Convert.ToString(GrdLTA[i, 2]);
                        DRow1["DesignationName"] = Convert.ToString(GrdLTA[i, 3]);
                        DRow1["DepartmentName"] = Convert.ToString(GrdLTA[i, 4]);
                        DRow1["LTAEligibleAmt"] = Convert.ToString(GrdLTA[i, 5]);
                        DRow1["ReimbruseAmt"] = Convert.ToString(GrdLTA[i, 6]);
                        DRow1["Taxable"] = Convert.ToString(GrdLTA[i, 7]);
                        DRow1["NonTaxable"] = Convert.ToString(GrdLTA[i, 8]);
                        DRow1["Payable"] = Convert.ToString(GrdLTA[i, 9]);
                        DRow1["SlNo"] = Convert.ToInt32(i + 1);
                        DtData1.Rows.Add(DRow1);
                    }
                }
                if (CmbPayable.Text == "Medical")
                {
                    for (int i = 1; i < GrdMedical.Rows.Count; i++)
                    {
                        DRow2 = DtData2.NewRow();
                        DRow2["TransactionNo"] = Convert.ToString(com);
                        DRow2["EmployeeCode"] = Convert.ToString(GrdMedical[i, 1]);
                        DRow2["EmployeeName"] = Convert.ToString(GrdMedical[i, 2]);
                        DRow2["DesignationName"] = Convert.ToString(GrdMedical[i, 3]);
                        DRow2["DepartmentName"] = Convert.ToString(GrdMedical[i, 4]);
                        DRow2["MedicalEligibleAmt"] = Convert.ToString(GrdMedical[i, 5]);
                        DRow2["ReimbruseAmt"] = Convert.ToString(GrdMedical[i, 6]);
                        DRow2["Taxable"] = Convert.ToString(GrdMedical[i, 7]);
                        DRow2["NonTaxable"] = Convert.ToString(GrdMedical[i, 8]);
                        DRow2["Payable"] = Convert.ToString(GrdMedical[i, 9]);
                        DRow2["SlNo"] = Convert.ToInt32(i + 1);
                        DtData2.Rows.Add(DRow2);
                    }
                }

                DtAllocate = DtData;
                DtAllocate1 = DtData1;
                DtAllocate2 = DtData2;
                dt = BL.VppEligible(com.ToString(), TxtTranDate.Text, CmbAccYear.Text,
                     IncNo, SWOT_MFG.MdlAuto.StrUserName,
                     (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType, CmbPayable.Text, DtAllocate1, DtAllocate2);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdVppPayable.Rows.Count = 1;
                    GrdVppPayable.Rows.Count = 2;
                    GrdLTA.Rows.Count = 1;
                    GrdLTA.Rows.Count = 2;
                    GrdMedical.Rows.Count = 1;
                    GrdMedical.Rows.Count = 2;
                   // SW.SetFunctionalrights("HR", "Bonus Details");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP5.Enabled = true;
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                if (TxtTranNo.Text == "")
                {
                    MessageBox.Show("Transaction No Should Not Be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtTranNo.Focus();
                }
                else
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
                GrdSVppPayable.Rows.Count = 1;
                dt = BL.SelectVppEligible("", "Fill", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSVppPayable.Rows.Add();
                        GrdSVppPayable[i + 1, 1] = dt.Rows[i]["TransactionNo"].ToString();
                        GrdSVppPayable[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["TransactionDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSVppPayable[i + 1, 3] = dt.Rows[i]["PayableType"].ToString();
                        //GrdSVppPayable[i + 1, 3] = dt.Rows[i]["Em"].ToString();
                       
                    }
                }
                SW.SWRowHeaderNocomp(GrdSVppPayable);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmVppPayaple_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWRowHeaderNocomp(GrdVppPayable);
                SW.SWRowHeaderNocomp(GrdSVppPayable);
                //SW.SetFunctionalrights("HR", "Bonus Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DTP5.Enabled = true;
                CodeGen();
                FillGrid();
             
                String TmpAccYr = null;
                String TmpAccYr1 = null;
                String TmpAccYr2 = null;
                int TmpFinYr = 0;
                int TmpBegYr = 0;
                String Tmpfile = null;
                int Yr = 0;
                int IncNo = 0;
                TmpAccYr = SW.SWGenAccYear();
                TmpBegYr = 2014;
                TmpAccYr2 = TmpAccYr.Substring(5, 4);
                TmpAccYr1 = TmpAccYr.Substring(0, 4);
                TmpFinYr = Convert.ToInt32(TmpAccYr2.ToString());
                IncNo = 1;
                for (Yr = TmpBegYr; Yr <= TmpFinYr - 1; Yr++)
                {
                    Tmpfile = Convert.ToInt32(Yr.ToString()) - 1 + "-" + Convert.ToInt32(Yr.ToString());
                    CmbAccYear.Items.Add(Tmpfile);
                    IncNo = IncNo + 1;
                }
                CmbAccYear.Items.Add(TmpAccYr);
                CmbAccYear.SelectedIndex = IncNo - 1;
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
            DataTable ds1 = new DataTable();
            GrdVppPayable.Rows.Count = 1;
            GrdLTA.Rows.Count = 1;
            GrdMedical.Rows.Count = 1;
            if (CmbPayable.Text == "VPP")
            {
                dt = BL.SelectVppEligible("", "BtnProcess", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdVppPayable.Rows.Add();
                        GrdVppPayable[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdVppPayable[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdVppPayable[i + 1, 3] = dt.Rows[i]["DesignationName"].ToString();
                        GrdVppPayable[i + 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdVppPayable);
            }
            if (CmbPayable.Text == "LTA")
            {
                dt = BL.SelectVppEligible("", "BtnProcess1", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdLTA.Rows.Add();
                        GrdLTA[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdLTA[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdLTA[i + 1, 3] = dt.Rows[i]["DesignationName"].ToString();
                        GrdLTA[i + 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                        GrdLTA[i + 1, 5] = dt.Rows[i]["Amount"].ToString();
                        if (dt.Rows[i]["MonthOrDaily"].ToString().ToUpper() == "MONTHLY")
                        {
                            GrdLTA[i + 1, 5] = (Double.Parse(dt.Rows[i]["Amount"].ToString()) * 12.00).ToString();//
                        }
                        else
                        {
                            GrdLTA[i + 1, 5] = dt.Rows[i]["Amount"].ToString();
                        }
                        GrdLTA[i + 1, 6] = dt.Rows[i]["CuurentReimbrusement"].ToString();
                        GrdLTA[i + 1, 8] = dt.Rows[i]["CuurentReimbrusement"].ToString();
                    }
                    SubTotal1();
                }
                SW.SWRowHeaderNocomp(GrdLTA);
            }
            if (CmbPayable.Text == "Medical")
            {
                dt = BL.SelectVppEligible("", "BtnProcess2", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdMedical.Rows.Add();
                        GrdMedical[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdMedical[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdMedical[i + 1, 3] = dt.Rows[i]["DesignationName"].ToString();
                        GrdMedical[i + 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                        if (dt.Rows[i]["MonthOrDaily"].ToString().ToUpper() == "MONTHLY")
                        {
                            GrdMedical[i + 1, 5] = (Double.Parse(dt.Rows[i]["Amount"].ToString()) * 12.00).ToString();//
                        }
                        else
                        {
                            GrdMedical[i + 1, 5] = dt.Rows[i]["Amount"].ToString();
                        }

                        GrdMedical[i + 1, 6] = dt.Rows[i]["CuurentReimbrusement"].ToString();
                        GrdMedical[i + 1, 8] = dt.Rows[i]["CuurentReimbrusement"].ToString();
                    }
                    SubTotal2();
                }
                SW.SWRowHeaderNocomp(GrdMedical);
            }
        }

        private void SubTotal()
        {
            SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
            Double _Basic, _DA;
            int currentrow = GrdVppPayable.Row;
            if (currentrow >= 1)
            {
                for (int i = 0; i < GrdVppPayable.Rows.Count - 1; i++)
                {
                    _Basic = Convert.ToDouble(GrdVppPayable[i + 1, 5]);
                    _DA = Convert.ToDouble(GrdVppPayable[i + 1, 6]);
                    GrdVppPayable[i + 1, 7] = _Basic * (_DA / 100);
                    GrdVppPayable[i + 1, 7] = Math.Round(Convert.ToDouble(GrdVppPayable[i + 1, 7]), 2);
                }
                SW.SWRowHeaderNocomp(GrdVppPayable);
            }
        }

        private void SubTotal1()
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                Double _Amount, _GridAmount;
                _Amount = 0;
                for (int i = 0; i < GrdLTA.Rows.Count - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdLTA[i + 1, 5]);
                    _GridAmount = Convert.ToDouble(GrdLTA[i + 1, 6]);
                    GrdLTA[i + 1, 7] = _Amount - _GridAmount;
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
        private void SubTotal2()
        {
            try
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                Double _Amount, _GridAmount;
                _Amount = 0;
                for (int i = 0; i < GrdMedical.Rows.Count - 1; i++)
                {
                    _Amount = Convert.ToDouble(GrdMedical[i + 1, 5]);
                    _GridAmount = Convert.ToDouble(GrdMedical[i + 1, 6]);
                    GrdMedical[i + 1, 7] = _Amount - _GridAmount;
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

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Bonus");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VppEligiable");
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

        private void TxtSTranNo_Enter(object sender, EventArgs e)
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

        private void TxtSTranNo_Leave(object sender, EventArgs e)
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Bonus":
                        SW.SWComSearch("select distinct TransactionNo,TransactionDate,PayableType from Tbl_VppEligibleHd Where AccountYear='" + CmbAcc.Text + "'", "Bonus", "TransactionNo", "TransactionDate",this, "where", "Transaction No", "Transaction Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Bonus":
                        TxtSTranNo.Text = FrmView.listvar;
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

        private void TxtSTranNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                Callsearch("Bonus");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VppEligiable");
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

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("Bonus");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VppEligiable");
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
        public void DisplayDtTable(String TransactionNo, String FlagType)
        {
            try
            {
                GrdVppPayable.Rows.Count = 1;
                dt = BL.SelectVppEligible(TransactionNo, "SelectDt", "");
                if (dt.Rows.Count > 0)
                {
                    GrdVppPayable.Rows.Count = 1;
                    for (int i = 0; i < dt.Rows.Count /*- 1*/; i++)
                    {
                        GrdVppPayable.Rows.Add();
                        GrdVppPayable[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdVppPayable[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdVppPayable[i + 1, 3] = dt.Rows[i]["DesignationName"].ToString();
                        GrdVppPayable[i + 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                        GrdVppPayable[i + 1, 5] = dt.Rows[i]["VppEligible"].ToString();
                        GrdVppPayable[i + 1, 6] = dt.Rows[i]["VppPercentage"].ToString();
                        GrdVppPayable[i + 1, 7] = dt.Rows[i]["VppPayable"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdVppPayable);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String TransactionNo, String FlagType)
        {
            try
            {
                dt = BL.SelectVppEligible(TransactionNo, "SelectHd", "");
                if (dt.Rows.Count > 0)
                {
                    TxtTranNo.Text = dt.Rows[0]["TransactionNo"].ToString();
                    TxtTranDate.Text = Convert.ToDateTime(dt.Rows[0]["TransactionDate"].ToString()).ToString("dd/MM/yyyy");
                    CmbAccYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    CmbPayable.Text = dt.Rows[0]["PayableType"].ToString();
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

        public void DisplayDt1Table(String TransactionNo, String FlagType)
        {
            try
            {
                GrdLTA.Rows.Count = 1;
                dt = BL.SelectVppEligible(TransactionNo, "SelectDt1", "");
                if (dt.Rows.Count > 0)
                {
                    GrdLTA.Rows.Count = 1;
                    for (int i = 0; i < dt.Rows.Count /*- 1*/; i++)
                    {
                        GrdLTA.Rows.Add();
                        GrdLTA[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdLTA[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdLTA[i + 1, 3] = dt.Rows[i]["DesignationName"].ToString();
                        GrdLTA[i + 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                        GrdLTA[i + 1, 5] = dt.Rows[i]["LTAEligibleAmt"].ToString();
                        GrdLTA[i + 1, 6] = dt.Rows[i]["ReimbruseAmt"].ToString();
                        GrdLTA[i + 1, 7] = dt.Rows[i]["Taxable"].ToString();
                        GrdLTA[i + 1, 8] = dt.Rows[i]["NonTaxable"].ToString();
                        GrdLTA[i + 1, 9] = dt.Rows[i]["Payable"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdLTA);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDt2Table(String TransactionNo, String FlagType)
        {
            try
            {
                GrdMedical.Rows.Count = 1;
                dt = BL.SelectVppEligible(TransactionNo, "SelectDt2", "");
                if (dt.Rows.Count > 0)
                {
                    GrdMedical.Rows.Count = 1;
                    for (int i = 0; i < dt.Rows.Count /*- 1*/; i++)
                    {
                        GrdMedical.Rows.Add();
                        GrdMedical[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdMedical[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        GrdMedical[i + 1, 3] = dt.Rows[i]["DesignationName"].ToString();
                        GrdMedical[i + 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                        GrdMedical[i + 1, 5] = dt.Rows[i]["MedicalEligibleAmt"].ToString();
                        GrdMedical[i + 1, 6] = dt.Rows[i]["ReimbruseAmt"].ToString();
                        GrdMedical[i + 1, 7] = dt.Rows[i]["Taxable"].ToString();
                        GrdMedical[i + 1, 8] = dt.Rows[i]["NonTaxable"].ToString();
                        GrdMedical[i + 1, 9] = dt.Rows[i]["Payable"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdMedical);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSVppPayable_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSVppPayable.MouseRow > 0)
                {
                    int Selectedrow = GrdSVppPayable.Row;
                    if (Selectedrow >= 1)
                    {
                        if (Convert.ToString(GrdSVppPayable[Selectedrow, 1]) != "")
                        {
                            if (GrdSVppPayable.ColSel == 4)
                            {
                                // FrmReconciliation_Activated("", e);
                                //SW.SetFunctionalrights("HR", "Bonus Details");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                DTP5.Enabled = false;
                                TxtTranNo.Text = Convert.ToString(GrdSVppPayable[Selectedrow, 1]);
                                TxtTranDate.Text = Convert.ToString(GrdSVppPayable[Selectedrow, 2]);
                                DisplayHeaderTable(Convert.ToString(GrdSVppPayable[Selectedrow, 1]), "SelectHd");
                                if (CmbPayable.Text == "VPP")
                                {
                                    DisplayDtTable(Convert.ToString(GrdSVppPayable[Selectedrow, 1]), "SelectDt");
                                    CmbPayable.Enabled = true;
                                }
                                if (CmbPayable.Text == "LTA")
                                {
                                    DisplayDt1Table(Convert.ToString(GrdSVppPayable[Selectedrow, 1]), "SelectDt1");
                                    CmbPayable.Enabled = true;
                                }
                                if (CmbPayable.Text == "Medical")
                                {
                                    DisplayDt2Table(Convert.ToString(GrdSVppPayable[Selectedrow, 1]), "SelectDt2");
                                    CmbPayable.Enabled = true;
                                }
                                Tbctrl.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (GrdSVppPayable.ColSel == 5)
                            {
                                // FrmReconciliation_Activated("", e);
                                //SW.SetFunctionalrights("HR", "Bonus Details");
                                //if (MdlAuto.StrDelete == "0")
                                //{
                                //    MessageBox.Show("Delete not allowed", CompanyName);
                                //    return;
                                //}
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectVppEligible(Convert.ToString(GrdSVppPayable[Selectedrow, 1]), "Delete", "");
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
                                    FillGrid();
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

        private void Tbctrl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (Tbctrl.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        DTP5.Enabled = true;
                        GrdVppPayable.Rows.Count = 1;
                        GrdVppPayable.Rows.Count = 2;
                        CodeGen();
                    }
                }
                if (Tbctrl.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    GrdVppPayable.Rows.Count = 1;
                    GrdVppPayable.Rows.Count = 2;
                    CodeGen();
                    String TmpAccYr = null;
                    String TmpAccYr1 = null;
                    String TmpAccYr2 = null;
                    int TmpFinYr = 0;
                    int TmpBegYr = 0;
                    String Tmpfile = null;
                    int Yr = 0;
                    int IncNo = 0;
                    TmpAccYr = SW.SWGenAccYear();
                    TmpBegYr = 2014;
                    TmpAccYr2 = TmpAccYr.Substring(5, 4);
                    TmpAccYr1 = TmpAccYr.Substring(0, 4);
                    TmpFinYr = Convert.ToInt32(TmpAccYr2.ToString());
                    IncNo = 1;
                    CmbAcc.Items.Clear();
                    for (Yr = TmpBegYr; Yr <= TmpFinYr - 1; Yr++)
                    {
                        Tmpfile = Convert.ToInt32(Yr.ToString()) - 1 + "-" + Convert.ToInt32(Yr.ToString());
                        CmbAcc.Items.Add(Tmpfile);
                        IncNo = IncNo + 1;
                    }
                    CmbAcc.Items.Add(TmpAccYr);
                    CmbAcc.SelectedIndex = IncNo - 1;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdVppPayable.Rows.Count = 1;
                        GrdVppPayable.Rows.Count = 2;
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        CodeGen();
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

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTranNo.Text != "")
                {
                    dt = BL.SelectVppEligible(TxtSTranNo.Text, "SelectHd", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count -1; i++)
                        {
                            GrdSVppPayable.Rows.Add();
                            GrdSVppPayable[i + 1, 1] = dt.Rows[i]["TransactionNo"].ToString();
                            GrdSVppPayable[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["TransactionDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSVppPayable[i + 1, 3] = dt.Rows[i]["PayableType"].ToString();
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

        private void GrdVppPayable_CellChanged(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            if (e.Col == 5 || e.Col == 6)
                SubTotal();
        }

        private void CmbPayable_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbPayable.Text == "VPP")
                {
                    GRPVPP.Visible = true;
                    GrdVppPayable.Visible = true;
                  
                    GrpMedical.Visible = false;
                    GrdMedical.Visible = false;

                    VPPLTA.Visible = false;
                    GrdLTA.Visible = false;

                }
                if (CmbPayable.Text == "LTA")
                {
                    GRPVPP.Visible = false;
                    GrdVppPayable.Visible = false;

                    GrpMedical.Visible = false;
                    GrdMedical.Visible = false;

                    VPPLTA.Visible = true;
                    GrdLTA.Visible = true;
                }
                if (CmbPayable.Text == "Medical")
                {
                    GRPVPP.Visible = false;
                    GrdVppPayable.Visible = false;

                    GrpMedical.Visible = true;
                    GrdMedical.Visible = true;

                    VPPLTA.Visible = false;
                    GrdLTA.Visible = false;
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
