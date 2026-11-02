using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmBonus : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        int IncNo;  
        DataTable dt = new DataTable();
        

        public FrmBonus()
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

        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_BonusHd", "IncNo", "", "", "", "");
            TxtTranNo.Text = "BON" + Convert.ToString(String.Format("{0:D3}", IncNo));
            TxtTranDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            CmbAccYear.Text = MdlAuto.StrAccYear;
            //String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
        }

        private void SubTotal()
        {
            Double _Basic, _DA, _Bonus,Pre;
            _Bonus = 0;
           Double TotBonus;
           

            for (int i = 0; i < GrdBonus.RowCount - 1; i++)
            {
                _Basic = Convert.ToDouble(GrdBonus.Rows[i].Cells[2].Value);
                _DA = Convert.ToDouble(GrdBonus.Rows[i].Cells[3].Value);
                _Bonus = Convert.ToDouble(_Basic + _DA);
                _Bonus = Convert.ToDouble(_Bonus);
                Pre = Convert.ToDouble(TxtBonus.Text);
                GrdBonus.Rows[i].Cells[4].Value = _Bonus * (Pre / 100);
                TotBonus = Convert.ToDouble(GrdBonus.Rows[i].Cells[4].Value);
                if ( Convert.ToDouble(GrdBonus.Rows[i].Cells[4].Value) > 10000)
                {
                    //MessageBox.Show("Max Eligible Bonus Is 10000", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdBonus.Rows[i].Cells[4].Value = 10000.00;
                    GrdBonus.Rows[i].Cells[4].Value = Convert.ToString(GrdBonus.Rows[i].Cells[4].Value);
                }
                
            }
            //Pre = Convert.ToDouble(TxtBonus.Text);
            //GrdBonus.Rows[i].Cells[4].Value = _Bonus * Pre;
            //TxtSubTotal.Text = (TotalAmt.ToString());
            //CalculateNetTotal();
        }
       
        private void FrmCashPayments_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdBonus);
                SW.SWRowHeaderNo(GrdBonus);
                SW.SWGridColor(GrdSBonus);
                SW.SWRowHeaderNo(GrdSBonus);
                SW.SetFunctionalrights("HR", "Bonus Details");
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

        private void FrmCashPayments_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCashPayments_FormClosing(object sender, FormClosingEventArgs e)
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
                    GrdBonus.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP5.Enabled = true;
                    CodeGen();
                    TxtBonus.Focus();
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
                SW.SWCntrlsClear(this);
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Bonus":
                        SW.SWComSearch("select distinct TransactionNo,TransactionDate,Bonus from Tbl_BonusHd Where AccountYear='" + MdlAuto.StrAccYear + "'", "Bonus", "TransactionNo", "TransactionDate", this, "where", "Transaction No", "Transaction Date", "Desc", "Bonus", "Bonus", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Employee":
                        SW.SWComSearch("select distinct a.EmployeeCode,a.EmployeeName,b.BASIC,b.DA from Tbl_EmployeeMaster a,Tbl_SalaryProcess b,Tbl_PayElementMapDt c where a.EmployeeCode=b.EmployeeCode and  a.EmployeeCode=c.EmployeeCode", "Employee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "b.BASIC", "BASIC", "b.DA", "DA", "", "", "", "", "", "", "", 0, "");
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

                    //case "Paidacc":
                    //    TxtAccountCode.Text = FrmView.listvar;
                    //    TxtAccountName.Text = FrmView.ListSubVar;
                    //    break;

                    case "Employee":
                        int RowCount = GrdBonus.RowCount;
                        if ((GrdBonus.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdBonus, FrmView.listvar, 0))
                            {
                                RowCount = GrdBonus.RowCount;
                                GrdBonus.Rows.Add();
                                GrdBonus.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdBonus.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdBonus.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdBonus.CurrentCell = GrdBonus.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Employees Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdBonus, FrmView.listvar, 0))
                            {
                                GrdBonus.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdBonus.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdBonus.CurrentRow.Cells[2].Selected = true;
                                GrdBonus.CurrentCell = GrdBonus.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Employee Already Exists", SW.strCompanyName);
                            }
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

        private void InsertTable(string FlagType)
        {
            try
            {
                dt.Rows.Clear();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtTranNo.Text ;// + "/" + TxtAccountYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("EmployeeName", typeof(string)));
                DtData.Columns.Add(new DataColumn("BasicValue", typeof(string)));
                DtData.Columns.Add(new DataColumn("DA", typeof(string)));
                DtData.Columns.Add(new DataColumn("Bonus", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdBonus.RowCount - 1; i++)
                {
                    //if (Convert.ToString(GrdBonus.Rows[i].Cells[7].Value) != "" && GrdBonus.Rows[i].Cells[7].Value != null)
                    {
                        DRow = DtData.NewRow();
                        DRow["TransactionNo"] = Convert.ToString(com);
                        DRow["EmployeeCode"] = Convert.ToString(GrdBonus.Rows[i].Cells[0].Value);
                        DRow["EmployeeName"] = Convert.ToString(GrdBonus.Rows[i].Cells[1].Value);
                        DRow["BasicValue"] = Convert.ToString(GrdBonus.Rows[i].Cells[2].Value);
                        DRow["DA"] = Convert.ToString(GrdBonus.Rows[i].Cells[3].Value);
                        DRow["Bonus"] = Convert.ToString(GrdBonus.Rows[i].Cells[4].Value);                                                                                             
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                dt = BL.Bonus(com.ToString(), TxtTranDate.Text, CmbAccYear.Text, TxtBonus.Text,
                     IncNo, SWOT_MFG.MdlAuto.StrUserName,
                     (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate, FlagType,TxtMax.Text);

                StrErrorResult = BL.checkErrorinDatatable(dt);
                if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    GrdBonus.Rows.Clear();
                    SW.SetFunctionalrights("HR", "Bonus Details");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DTP5.Enabled = true;
                    CodeGen();
                    TxtBonus.Focus();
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

        public void DisplayDtTable(String TransactionNo, String FlagType)
        {
            try
            {
                GrdBonus.Rows.Clear();
                //string TransactionNo = Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value);
                dt = BL.SelectBonus(TransactionNo, "SelectDt","");
                if (dt.Rows.Count > 0)
                {
                    GrdBonus.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdBonus.Rows.Add();

                        GrdBonus.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdBonus.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                        GrdBonus.Rows[i].Cells[2].Value = dt.Rows[i]["BasicValue"].ToString();
                        GrdBonus.Rows[i].Cells[3].Value = dt.Rows[i]["DA"].ToString();
                        GrdBonus.Rows[i].Cells[4].Value = dt.Rows[i]["Bonus"].ToString();

                    }
                    //SubTotal();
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

        public void DisplayHeaderTable(String TransactionNo, String FlagType)
        {
            try
            {
                //string SlNo = Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value);
                dt = BL.SelectBonus(TransactionNo, "SelectHd","");
                if (dt.Rows.Count > 0)
                {
                    TxtTranNo.Text = dt.Rows[0]["TransactionNo"].ToString();
                    TxtTranDate.Text = Convert.ToDateTime(dt.Rows[0]["TransactionDate"].ToString()).ToString("dd/MM/yyyy");
                    CmbAccYear.Text = dt.Rows[0]["AccountYear"].ToString();
                    TxtBonus.Text = dt.Rows[0]["Bonus"].ToString();
                    TxtMax.Text = dt.Rows[0]["EligibleBonus"].ToString();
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
                GrdSBonus.Rows.Clear();
                dt = BL.SelectBonus("", "Fill","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdSBonus.Rows.Add();
                        GrdSBonus.Rows[i].Cells[0].Value = dt.Rows[i]["TransactionNo"].ToString();
                        GrdSBonus.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["TransactionDate"].ToString()).ToString("dd/MM/yyyy");
                        GrdSBonus.Rows[i].Cells[2].Value = dt.Rows[i]["Bonus"].ToString();
                       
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


        private void TbCtrlCashReceipts_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlRecon.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        DTP5.Enabled = true;
                        GrdBonus.Rows.Clear();
                        CodeGen();
                    }
                    //BtnSubmit.Text = "&Submit";
                }
                if (TbCtrlRecon.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    GrdBonus.Rows.Clear();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        GrdBonus.Rows.Clear();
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

 
        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTranDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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

        private void TxtAccountCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Paidacc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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

        private void TxtAccountCode_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(TxtAccountName, LblAcc, 0);
             
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccountCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Paidacc");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtAccountCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Paidacc");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtAccountCode_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblReceivedHelp.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtBalance_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtBonus.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTotalReceipts_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(TxtTotalReceipts.Text, e);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtTotalPayments_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(TxtTotalPayments.Text, e);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtDifferenceAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    SW.SWNumeric(TxtDifferenceAmt.Text, e);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }



        private void BtnProcess_Click(object sender, EventArgs e)
        {
            
                if (TxtBonus.Text == "")
                {
                    MessageBox.Show("Enter The Bonus", SW.strCompanyName);
                    TxtBonus.Focus();
                    return;
                }


                DataTable ds1 = new DataTable();
                dt = BL.SelectBonus("", "BtnProcess",CmbAccYear.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdBonus.Rows.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdBonus.Rows.Add();
                        GrdBonus.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdBonus.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                        GrdBonus.Rows[i].Cells[2].Value = dt.Rows[i]["Basic"].ToString();
                        GrdBonus.Rows[i].Cells[3].Value = dt.Rows[i]["DA"].ToString();

                    }
                    SubTotal();
                }
            
                 
            }
        
    
    

        

        private void DTP5_Leave(object sender, EventArgs e)
        {
            try
            {
                string strmaxdate = "";
                strmaxdate = SW.SWGetMaxDate("Tbl_BonusHd", "TransactionDate", "SUBSTRING(Codegen,1,4)", Convert.ToDateTime(TxtTranDate.Text).ToString("yyMM"), "", "");
                if (Convert.ToDateTime(TxtTranDate.Text) < Convert.ToDateTime(strmaxdate))
                {
                    TxtTranDate.Text = "";
                    MessageBox.Show("Invalid Date");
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

        private void FrmReconciliation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Reconciliation Statement", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Reconciliation Statement", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        

        private void TxtSTranNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Bonus");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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
                SW.VisibleF1Hlp(TxtSTranNo, LblHelp, 0);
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
                        Callsearch("Bonus");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
                        FrmV.ShowDialog(this);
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

        private void TxtSTranNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Bonus");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Reconciliation");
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

        private void TxtSTranNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void GrdSBonus_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void GrdSBonus_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSBonus);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSBonus_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSBonus);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMax_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtBonus.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMax_Leave(object sender, EventArgs e)
        {
            double bonus = 0;
            double bonus1;
            bonus = Convert.ToDouble(TxtMax.Text);
            if (bonus >10000)
            {
                MessageBox.Show("Max Eligible Bonus Is 10000", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                bonus1 = 10000.00;
                TxtMax.Text = Convert.ToString(bonus1);
            }
        }

        private void GrdBonus_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBonus_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBonus);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Bonus");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Bonus");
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

        private void TxtSTranNo_Enter_1(object sender, EventArgs e)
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

        private void TxtSTranNo_Leave_1(object sender, EventArgs e)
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

        private void TxtSTranNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
               
                    Callsearch("Bonus");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Bonus");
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

        private void TxtSTranNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("Bonus");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Bonus");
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

        private void GrdSBonus_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSBonus.CurrentCell.ColumnIndex == 3)
                    {
                       // FrmReconciliation_Activated("", e);
                        SW.SetFunctionalrights("HR", "Bonus Details");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DTP5.Enabled = false;
                        TxtTranNo.Text = Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value);
                        //string[] Payment;
                        //Payment = Pay.Split("/".ToCharArray());
                        //TxtSlNo.Text = Pay.ToString().Substring(6);
                        //TxtAccountYear.Text = Payment[1];
                        TxtTranDate.Text = Convert.ToString(GrdSBonus.CurrentRow.Cells[1].Value);
                        DisplayHeaderTable(Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value), "SelectDt");
                        TbCtrlRecon.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSBonus.CurrentCell.ColumnIndex == 4)
                    {
                       // FrmReconciliation_Activated("", e);
                        SW.SetFunctionalrights("HR", "Bonus Details");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectBonus(Convert.ToString(GrdSBonus.CurrentRow.Cells[0].Value), "Delete","");
                            //DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdSRecon.CurrentRow.Cells[0].Value), "GSP", "Delete");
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTranNo_TextChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTranNo.Text != "")
                {
                    dt = BL.SelectBonus(TxtSTranNo.Text, "SelectHd","");
                    GrdSBonus.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSBonus.Rows.Add();
                            GrdSBonus.Rows[i].Cells[0].Value = dt.Rows[i]["TransactionNo"].ToString();
                            GrdSBonus.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["TransactionDate"].ToString()).ToString("dd/MM/yyyy");
                            GrdSBonus.Rows[i].Cells[2].Value = dt.Rows[i]["Bonus"].ToString();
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

        private void TxtBonus_TextChanged(object sender, EventArgs e)
        {
            

        }

        private void TxtTranDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTranDate);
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
