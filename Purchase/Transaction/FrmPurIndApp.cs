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
    public partial class FrmPurIndApp : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();     
        Blayer BL = new Blayer();      
        String StrAction, ErrorResult;
        private int Approval = 8;
        public FrmPurIndApp()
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
            SW.SetFunctionalrights("Purchase", "Purchase Indent Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridPurIndApp.Enabled = true;
            DisplayIndentDetails();
            Column checkboxCol = GridPurIndApp.Cols[Approval];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;
            BtnEnable();
            GrpBox2.Focus();
            GridPurIndApp.Cols[9].Editor = this.textBox1;
        }

        private void BtnEnable()
        {
            if (GridPurIndApp.Rows.Count == 1)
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
            SW.SetFunctionalrights("Purchase", "Purchase Indent Approval");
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
            int Selectedrow = GridPurIndApp.Row;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("IndentNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Approve", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("IndentType", typeof(String)));

            for (int i = 0; i < GridPurIndApp.Rows.Count - 1; i++)
            {
                String Approved = Convert.ToString(GridPurIndApp[i + 1, 8]);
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
                    DRow["IndentNo"] = Convert.ToString(GridPurIndApp[i + 1, 1]);
                    DRow["Approve"] = ChkApproved;
                    DRow["Remarks"] = Convert.ToString(GridPurIndApp[i + 1, 9]);
                    DRow["UserId"] = MdlAuto.StrUserName;
                    DRow["EntryDate"] = SW.SWDateNow().ToString();
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DRow["IndentType"] = Convert.ToString(GridPurIndApp[i + 1, 6]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.PurIndApp(DtAllocate);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(GridPurIndApp[Selectedrow, 1] + "  " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridPurIndApp.Rows.Count = 1;
                SW.SetFunctionalrights("Purchase", "Purchase Indent Approval");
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
            GridPurIndApp.Rows.Count = 1;
            DataTable DT = BL.SelectPurIndApp("FillApprovedIndent", MdlAuto.StrAccYear, TxtIndentNo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPurIndApp.Rows.Add();
                    GridPurIndApp[i + 1, 1] = DT.Rows[i]["PurchaseIndentNo"].ToString();
                    GridPurIndApp[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    GridPurIndApp[i + 1, 3] = DT.Rows[i]["EmployeeName"].ToString();
                    GridPurIndApp[i + 1, 4] = DT.Rows[i]["DepartmentName"].ToString();
                    GridPurIndApp[i + 1, 5] = "Report";
                    GridPurIndApp[i + 1, 6] = DT.Rows[i]["IndentType"].ToString();
                    GridPurIndApp[i + 1, 7] = "Select";
                    if (Convert.ToString(DT.Rows[i]["Approve"]) == "1")
                    {
                        GridPurIndApp.Cols[8].Caption = "Approval";
                        GridPurIndApp[i + 1, 8] = true;
                    }
                    else
                    {
                        GridPurIndApp.Cols[8].Caption = "Approval";
                        GridPurIndApp[i + 1, 8] = false;
                    }
                    GridPurIndApp[i + 1, 9] = DT.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(GridPurIndApp);
            }
        }

        private void DisplayIndentDetails()
        {
            GridPurIndApp.Rows.Count = 1;
            DataTable DT = BL.SelectPurIndApp("FillUnApproveIndent", MdlAuto.StrAccYear,TxtIndentNo.Text);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPurIndApp.Rows.Add();
                    GridPurIndApp[i + 1, 1] = DT.Rows[i]["PurchaseIndentNo"].ToString();
                    GridPurIndApp[i + 1, 2] = Convert.ToDateTime(DT.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    GridPurIndApp[i + 1, 3] = DT.Rows[i]["EmployeeName"].ToString();
                    GridPurIndApp[i + 1, 4] = DT.Rows[i]["DepartmentName"].ToString();
                    GridPurIndApp[i + 1, 5] = "Report";
                   
                    GridPurIndApp[i + 1, 6] = DT.Rows[i]["IndentType"].ToString();
                    GridPurIndApp[i + 1, 7] = "Select";
                }
                SW.SWRowHeaderNocomp(GridPurIndApp);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            int Count = 0;
            int RowCount = GridPurIndApp.Rows.Count;
            int i = 0, j = 0, k = 0;
            
                while (j < RowCount - 1)
                {
                    if (Convert.ToBoolean(GridPurIndApp[j + 1, "Approval"]) != true)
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
                    if (Convert.ToBoolean(GridPurIndApp[i + 1, "Approval"]) != true)
                    {
                        GridPurIndApp.Rows.Remove(GridPurIndApp.Rows[i + 1]);
                        RowCount = GridPurIndApp.Rows.Count;
                        SW.SWRowHeaderNocomp(GridPurIndApp);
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
                GridPurIndApp.Col = 8;
                return;
            }
            while (k < RowCount - 1)
            {
                if (Convert.ToBoolean(GridPurIndApp[k + 1, "Approval"]) == true && Convert.ToString(GridPurIndApp[k + 1, 6]) == "")
                {
                    MessageBox.Show("Select Indent Type");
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
                GridPurIndApp.Enabled = true;
                if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    GridPurIndApp.Rows.Count = 1;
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
                SW.SetFunctionalrights("Purchase", "Purchase Indent Approval");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                GridPurIndApp.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                DisplayIndentDetails();
                BtnEnable();
            }
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GridPurIndApp.Rows.Count - 1; i++)
                {
                    GridPurIndApp.Cols[8].Caption = "Approval";
                    GridPurIndApp[i + 1, 8] = true;
                }
            }
            else
            {
                for (int i = 0; i < GridPurIndApp.Rows.Count - 1; i++)
                {
                    GridPurIndApp.Cols[8].Caption = "Approval";
                    GridPurIndApp[i + 1, 8] = false;
                }
            }
        }

        private void GridPurIndApp_Click(object sender, EventArgs e)
        {
            int selectedRow = GridPurIndApp.Row;
            if (GridPurIndApp.ColSel == 5 && (Convert.ToString(GridPurIndApp[selectedRow, 1]) != "" || GridPurIndApp[selectedRow, 1] != null))
            {
                FrmRptView frmrep = new FrmRptView("Reports\\PurIndentTran.rpt", ("({Tbl_PurIndentHd.Indent_No} = '") + Convert.ToString(GridPurIndApp[selectedRow, 1]) + "')", "Bt", "", "", 0, "");
                frmrep.Show();
            }
            if (GridPurIndApp.ColSel == 7 && (Convert.ToString(GridPurIndApp[selectedRow, 1]) != "" || GridPurIndApp[selectedRow, 1] != null))
            {
                String IndentNo = Convert.ToString(GridPurIndApp[selectedRow, 1]);

                if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                {
                    FrmPurIndentBudget PurIndentBudget = new FrmPurIndentBudget(IndentNo);
                    PurIndentBudget.Dock = DockStyle.None;
                    PurIndentBudget.Location = new Point(1, 0);
                    PurIndentBudget.StartPosition = FormStartPosition.CenterParent;
                    PurIndentBudget.Show();
                    PurIndentBudget.call();
                    PurIndentBudget.BringToFront();
                    DisplayIndentDetails();
                }
                else
                {
                    FrmPurIndent PurIndent = new FrmPurIndent(IndentNo);
                    PurIndent.Dock = DockStyle.None;
                    PurIndent.Location = new Point(1, 0);
                    PurIndent.StartPosition = FormStartPosition.CenterParent;
                    PurIndent.Show();
                    PurIndent.call();
                    PurIndent.BringToFront();
                    DisplayIndentDetails();
                }
             
            }
        }

        private void GridPurIndApp_SetupEditor(object sender, RowColEventArgs e)
        {
            GridPurIndApp.Cols[9].Editor = this.textBox1;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtIndentNo.Clear();
        }

        private void TxtIndentNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Indent");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentApproval");
            FrmV.ShowDialog(this);
        }

        private void TxtIndentNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentApproval");
                FrmV.ShowDialog(this);
           }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtIndentNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                Callsearch("Indent");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "IndentApproval");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
        }

        private void TxtIndentNo_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }

        private void TxtIndentNo_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
              
                case "Indent":
                    if (ChkAppInd.Checked == false)
                    {
                        SW.SWComSearch("PurchaseCallSearch", "PurchaseindentUnAppCallsearch", "Indent", MdlAuto.StrAccYear, TxtIndentNo.Text, "", "", "", "", "", "", "");
                    }
                    else 
                    {
                        SW.SWComSearch("PurchaseCallSearch", "PurchaseindentAppCallsearch", "Indent", MdlAuto.StrAccYear, TxtIndentNo.Text, "", "", "", "", "", "", "");
                    }
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {

                case "Indent":
                    TxtIndentNo.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void TxtIndentNo_TextChanged(object sender, EventArgs e)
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
