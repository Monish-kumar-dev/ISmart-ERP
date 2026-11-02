using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmCashExpenseApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();     
        Blayer BL = new Blayer();      
        String StrAction, ErrorResult;
        private int Approval = 7;
        public FrmCashExpenseApproval()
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

        private void FrmPurIndApp_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Purchase", "Cash Expenses Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GrdCashExpenseApp.Enabled = true;
            DisplayIndentDetails();
            Column checkboxCol = GrdCashExpenseApp.Cols[Approval];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;
            BtnEnable();
            GrpBox2.Focus();
        
        }

        private void BtnEnable()
        {
            if (GrdCashExpenseApp.Rows.Count == 1)
            {
                BtnSubmit.Enabled = false;
            }
            else
            {
                BtnSubmit.Enabled = true;
            }
        }

        private void FrmPurIndApp_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void FrmPurIndApp_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Cash Expenses Approval");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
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

        private void InsertTable(string FlagType)
        {
            int Selectedrow = GrdCashExpenseApp.Row;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("CashExpenseNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Department", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthC", typeof(String)));
            DtData.Columns.Add(new DataColumn("ExpenseType", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approve", typeof(int)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
   

            for (int i = 0; i < GrdCashExpenseApp.Rows.Count - 1; i++)
            {
                String Approved = Convert.ToString(GrdCashExpenseApp[i + 1, 7]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["CashExpenseNo"] = Convert.ToString(GrdCashExpenseApp[i + 1, 1]);
                    DRow["EntryDate"] = Convert.ToString(GrdCashExpenseApp[i + 1, 2]);
                    DRow["Department"] = Convert.ToString(GrdCashExpenseApp[i + 1, 3]);
                    DRow["MonthC"] = Convert.ToString(GrdCashExpenseApp[i + 1, 4]);
                    DRow["ExpenseType"] = Convert.ToString(GrdCashExpenseApp[i + 1, 5]);
                    DRow["Approve"] = ChkApproved;
                    DRow["Remarks"] = Convert.ToString(GrdCashExpenseApp[i + 1, 7]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.CashExpenseApp(DtAllocate);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(GrdCashExpenseApp[Selectedrow, 1] + "  " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdCashExpenseApp.Rows.Count = 1;
                SW.SetFunctionalrights("Purchase", "Cash Expenses Approval");
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void ChkAppInd_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAppInd.Checked == true)
            {
                BtnSubmit.Enabled = false;
                DisplayAppDetails();
            }
            else
            {
                BtnSubmit.Enabled = true;
                DisplayIndentDetails();
                BtnEnable();
                ChkSlAccQty.Checked = false;
            }
        }

        private void DisplayAppDetails()
        {
            GrdCashExpenseApp.Rows.Count = 1;
            DataTable DT = BL.SelectPurIndApp("FillApprovedIndent", MdlAuto.StrAccYear, TxtCashExpNo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdCashExpenseApp.Rows.Add();
                    GrdCashExpenseApp[i + 1, 1] = DT.Rows[i]["PurchaseIndentNo"].ToString();
                    GrdCashExpenseApp[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    GrdCashExpenseApp[i + 1, 3] = DT.Rows[i]["EmployeeName"].ToString();
                    GrdCashExpenseApp[i + 1, 4] = DT.Rows[i]["DepartmentName"].ToString();
                    GrdCashExpenseApp[i + 1, 5] = "Report";
                    GrdCashExpenseApp[i + 1, 6] = DT.Rows[i]["IndentType"].ToString();
                    if (Convert.ToString(DT.Rows[i]["Approve"]) == "1")
                    {
                        GrdCashExpenseApp.Cols[7].Caption = "Approval";
                        GrdCashExpenseApp[i + 1, 7] = true;
                    }
                    else
                    {
                        GrdCashExpenseApp.Cols[7].Caption = "Approval";
                        GrdCashExpenseApp[i + 1, 7] = false;
                    }
                    GrdCashExpenseApp[i + 1, 8] = DT.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdCashExpenseApp);
            }
        }

        private void DisplayIndentDetails()
        {
            GrdCashExpenseApp.Rows.Count = 1;
            DataTable DT = BL.SelectCashExpenseApp("FillUnApproveIndent", MdlAuto.StrAccYear,TxtCashExpNo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdCashExpenseApp.Rows.Add();
                    GrdCashExpenseApp[i + 1, 1] = DT.Rows[i]["CashExpNo"].ToString();
                    GrdCashExpenseApp[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["CashExpDate"]).ToString("dd/MM/yyyy");
                    GrdCashExpenseApp[i + 1, 3] = DT.Rows[i]["Department"].ToString();
                    GrdCashExpenseApp[i + 1, 4] = DT.Rows[i]["CMonth"].ToString();
                    GrdCashExpenseApp[i + 1, 5] = DT.Rows[i]["CETYPE"].ToString();
                    //GrdCashExpenseApp[i + 1, 7] = "Select";
                }
                SW.SWRowHeaderNocomp(GrdCashExpenseApp);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int Count = 0;
            int RowCount = GrdCashExpenseApp.Rows.Count;
            int i = 0, j = 0, k = 0;
            
                while (j < RowCount - 1)
                {
                    if (Convert.ToBoolean(GrdCashExpenseApp[j + 1, "Approval"]) != true)
                    {
                        Count = Count + 1;
                        j = j + 1;
                    }
                    else
                    {
                        j = j + 1;
                    }
                }
           
            if (RowCount != Count + 1)
            {
                while (i < RowCount - 1)
                {
                    if (Convert.ToBoolean(GrdCashExpenseApp[i + 1, "Approval"]) != true)
                    {
                        GrdCashExpenseApp.Rows.Remove(GrdCashExpenseApp.Rows[i + 1]);
                        RowCount = GrdCashExpenseApp.Rows.Count;
                        SW.SWRowHeaderNocomp(GrdCashExpenseApp);
                    }
                    else
                    {
                        i = i + 1;
                    }
                }
            }
            else
            {
                MessageBox.Show("Select Any one to Approval");
                GrdCashExpenseApp.Col = 7;
                return;
            }
            while (k < RowCount - 1)
            {
                if (Convert.ToBoolean(GrdCashExpenseApp[k + 1, "Approval"]) == true && Convert.ToString(GrdCashExpenseApp[k + 1, 3]) == "")
                {
                    MessageBox.Show("DepartMent Should not Be empty");
                    return;
                }
                else
                {
                    k = k + 1;
                }
            }
            if (BtnSubmit.Text == "&Approval")
            {
                StrAction = "Save";
                SW.SWTxtBoxReadOnlyFalse(this);
                SW.SWFormButtonStatus(this, StrAction);
                GrdCashExpenseApp.Enabled = true;
                if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    GrdCashExpenseApp.Rows.Count = 1;
                    DisplayIndentDetails();
                    BtnEnable();
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Cash Expenses Approval");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GrdCashExpenseApp.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                DisplayIndentDetails();
                BtnEnable();
            }
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdCashExpenseApp.Rows.Count - 1; i++)
                {
                    GrdCashExpenseApp.Cols[8].Caption = "Approval";
                    GrdCashExpenseApp[i + 1, 8] = true;
                }
            }
            else
            {
                for (int i = 0; i < GrdCashExpenseApp.Rows.Count - 1; i++)
                {
                    GrdCashExpenseApp.Cols[8].Caption = "Approval";
                    GrdCashExpenseApp[i + 1, 8] = false;
                }
            }
        }

        private void GrdCashExpenseApp_Click(object sender, EventArgs e)
        {
            int selectedRow = GrdCashExpenseApp.Row;
            //if (GrdCashExpenseApp.ColSel == 5 && (Convert.ToString(GrdCashExpenseApp[selectedRow, 1]) != "" || GrdCashExpenseApp[selectedRow, 1] != null))
            //{
            //    FrmRptView frmrep = new FrmRptView("Reports\\PurIndentTran.rpt", ("({Tbl_PurIndentHd.Indent_No} = '") + Convert.ToString(GrdCashExpenseApp[selectedRow, 1]) + "')", "Bt", "", "", 0, "");
            //    frmrep.Show();
            //}
            if (GrdCashExpenseApp.ColSel == 6 && (Convert.ToString(GrdCashExpenseApp[selectedRow, 1]) != "" || GrdCashExpenseApp[selectedRow, 1] != null))
            {
                    String CaseExpenseNo = Convert.ToString(GrdCashExpenseApp[selectedRow, 1]);
                    FrmCashExpenses SerPoAmd = new FrmCashExpenses(CaseExpenseNo);
                    SerPoAmd.Dock = DockStyle.None;
                    SerPoAmd.Location = new Point(1, 0);
                    SerPoAmd.StartPosition = FormStartPosition.CenterParent;
                    SerPoAmd.Show();
                    SerPoAmd.call();
                    SerPoAmd.BringToFront();
                    //DisplayIndentDetails();


                    //FrmCashExpenses SerPoAmd = new FrmCashExpenses();
                    //SerPoAmd.Dock = DockStyle.None;

                    //splitContainer1.Panel2.Controls.Clear();
                    //SerPoAmd.TopLevel = false;
                    //SerPoAmd.Parent = this.splitContainer1.Panel2;
                  
                    //splitContainer1.Panel2.Controls.Add(SerPoAmd);
                    //SerPoAmd.Location = new Point(((Convert.ToInt32(splitContainer1.ClientSize.Width) - Convert.ToInt32(SerPoAmd.Width)) / 2), 0);
                    //SerPoAmd.WindowState = FormWindowState.Normal;
                    //SerPoAmd.StartPosition = FormStartPosition.CenterParent;
                    //SerPoAmd.Show();
                    //SerPoAmd.BringToFront();

            }
            
        }

        private void GridPurIndApp_SetupEditor(object sender, RowColEventArgs e)
        {
            //GrdCashExpenseApp.Cols[9].Editor = this.textBox1;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtCashExpNo.Clear();
        }

        private void TxtCashExpNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ExpenseNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CaseExpApproval");
            FrmV.ShowDialog(this);
        }

        private void TxtCashExpNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("ExpenseNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CaseExpApproval");
                FrmV.ShowDialog(this);
           }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtCashExpNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                Callsearch("ExpenseNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CaseExpApproval");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
        }

        private void TxtCashExpNo_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }

        private void TxtCashExpNo_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {

                case "ExpenseNo":
                    if (ChkAppInd.Checked == false)
                    {
                        SW.SWComSearch("PurchaseCallSearch", "CashExpenswUnAppCallsearch", "ExpenseNo", MdlAuto.StrAccYear, TxtCashExpNo.Text, "", "", "", "", "", "", "");
                    }
                    else 
                    {
                        SW.SWComSearch("PurchaseCallSearch", "CaseExpAppCallsearch", "Indent", MdlAuto.StrAccYear, TxtCashExpNo.Text, "", "", "", "", "", "", "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "ExpenseNo":
                    TxtCashExpNo.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void TxtCashExpNo_TextChanged(object sender, EventArgs e)
        {
            if (ChkAppInd.Checked == false)
            {
                DisplayIndentDetails();
            }
            else
            {
                DisplayAppDetails();
            }
        }

       
    
    }
}
