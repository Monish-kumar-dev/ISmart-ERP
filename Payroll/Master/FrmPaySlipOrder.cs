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
    public partial class FrmPaySlipOrder : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();     
       

        public FrmPaySlipOrder()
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

        private void FrmPaySlipOrder_Load(object sender, EventArgs e)
        {
            try
            {
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
                SW.SWFormColor(this);
                SW.SWGridColor(GrdPaySlipOrder);
                SW.SWRowHeaderNo(GrdPaySlipOrder);
                SW.SetFunctionalrights("HR", "Pay Slip Order");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdPaySlipOrder.Focus();
                FillGrid();

              
                if (GrdPaySlipOrder.RowCount > 1)
                {
                    SW.SWFormButtonStatus(this, "Update");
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
            DataTable Dt1 = new DataTable();
            Dt1 = BL.PaySlipOrder(Dt1, "Select");
            if (Dt1.Rows.Count > 0)
            {
                for (int i = 0; i < Dt1.Rows.Count; i++)
                {
                    GrdPaySlipOrder.Rows.Add();
                    GrdPaySlipOrder.Rows[i].Cells[0].Value = Dt1.Rows[i]["PayElement"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[1].Value = Dt1.Rows[i]["Description"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[2].Value = Dt1.Rows[i]["AmountType"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[3].Value = Dt1.Rows[i]["Amount"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[4].Value = Dt1.Rows[i]["MonthlyDaily"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[5].Value = Dt1.Rows[i]["DaysWorked"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[6].Value = Dt1.Rows[i]["ED"].ToString();
                    GrdPaySlipOrder.Rows[i].Cells[7].Value = Dt1.Rows[i]["ShortName"].ToString();
                }
            }
        }

        private void FrmPaySlipOrder_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPaySlipOrder_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Pay Slip Order");
                e.Cancel = true;
                this.Hide();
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "PayElememtMaster":
                    SW.SWComSearch("select distinct ElementCode,Description,ED from Tbl_PayElementMaster where ElementCode not in (select PayElement from Tbl_PaySlipOrder)", "PayElememtMaster", "ElementCode", "Description", this, "where", "Pay Element", "Element Name", "Asc", "ED", "Earning / Deduction", "", "", "", "", "", "", "", "", "", 0, "");
                    //SW.SWComSearch("select distinct ElementCode,Description,ED from Tbl_PayElementMaster where ElementCode not in (select PayElement from TmpPaySlipOrder)", "PayElememtMaster", "ElementCode", "Description", this, "Where", "Pay Element", "Element Name", "Asc", "ED", "Earning / Deduction", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "PayElememtMaster":
                    int RowCount = GrdPaySlipOrder.RowCount;
                    if ((GrdPaySlipOrder.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdPaySlipOrder, FrmView.listvar, 0))
                        {
                            RowCount = GrdPaySlipOrder.RowCount;
                            GrdPaySlipOrder.Rows.Add();
                            GrdPaySlipOrder.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdPaySlipOrder.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdPaySlipOrder.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar1;
                            GrdPaySlipOrder.Rows[RowCount].Cells[0].Selected = true;
                            GrdPaySlipOrder.CurrentCell = GrdPaySlipOrder.Rows[RowCount].Cells[0];
                        }
                        else
                        {
                            MessageBox.Show("Pay Element Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdPaySlipOrder, FrmView.listvar, 0))
                        {
                            RowCount = GrdPaySlipOrder.RowCount;
                            GrdPaySlipOrder.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdPaySlipOrder.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdPaySlipOrder.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("Pay Element Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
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
        private void ReadGrid()
        {
            DataTable dt1 = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("PayElement", typeof(String)));
            DtData1.Columns.Add(new DataColumn("AmountType", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData1.Columns.Add(new DataColumn("MonthlyDaily", typeof(String)));
            DtData1.Columns.Add(new DataColumn("DaysWorked", typeof(String)));
            DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData1.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdPaySlipOrder.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["PayElement"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[0].Value);
                DRow1["AmountType"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[2].Value);
                DRow1["Amount"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[3].Value);
                DRow1["MonthlyDaily"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[4].Value);
                DRow1["DaysWorked"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[5].Value);

                DRow1["SlNo"] = Convert.ToInt32(i + 1);
                DRow1["UserId"] = MdlAuto.StrUserName;
                DRow1["EntryDate"] = EntryDate;
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
            //BL.ReadGrid(DtAllocate1);
        }

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PayElement", typeof(String)));
            DtData.Columns.Add(new DataColumn("AmountType", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthlyDaily", typeof(String)));
            DtData.Columns.Add(new DataColumn("DaysWorked", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            for (int i = 0; i < GrdPaySlipOrder.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PayElement"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[0].Value);
                DRow["AmountType"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[2].Value);
                DRow["Amount"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[3].Value);
                DRow["MonthlyDaily"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[4].Value);
                DRow["DaysWorked"] = Convert.ToString(GrdPaySlipOrder.Rows[i].Cells[5].Value);

                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.PaySlipOrder(DtAllocate, Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdPaySlipOrder.Rows.Clear();
                SW.SetFunctionalrights("HR", "Pay Slip Order");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                this.Close();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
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
                    if (SW.SWGridValidate(GrdPaySlipOrder))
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
                    SW.SetFunctionalrights("HR", "Pay Slip Order");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdPaySlipOrder.Rows.Clear();
                    StrAction = "Save";
                    //this.Close();
                    FillGrid();
                    if (GrdPaySlipOrder.RowCount > 1)
                    {
                        SW.SWFormButtonStatus(this, "Update");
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

        private void GrdPaySlipOrder_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 0)
                {
                    //if (BtnSubmit.Text == "&Submit")
                    //{
                        Callsearch("PayElememtMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlipOrder");
                        FrmV.ShowDialog(this);

                    //}
                    //else
                    //{
                    //    ReadGrid();
                    //    Callsearch("PayElememtMaster");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlipOrder");
                    //    FrmV.ShowDialog(this);
                    //}
                   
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

        private void GrdPaySlipOrder_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdPaySlipOrder.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPaySlipOrder_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPaySlipOrder_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPaySlipOrder, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 0)
                    {
                        ReadGrid();
                        Callsearch("PayElememtMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlipOrder");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdPaySlipOrder);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPaySlipOrder.Rows.Insert(GrdPaySlipOrder.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdPaySlipOrder);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPaySlipOrder_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 0)
                    {
                        ReadGrid();
                        Callsearch("PayElememtMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PaySlipOrder");
                        FrmV.ShowDialog(this);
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

        private void GrdPaySlipOrder_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPaySlipOrder);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPaySlipOrder_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPaySlipOrder);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPaySlipOrder_Activated(object sender, EventArgs e)
        {
            try
            {
                DataTable Dt1 = new DataTable();
                Dt1 = BL.PaySlipOrder(Dt1, "Select");
                if (Dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {
                        GrdPaySlipOrder.Rows.Add();
                        GrdPaySlipOrder.Rows[i].Cells[0].Value = Dt1.Rows[i]["PayElement"].ToString();
                        GrdPaySlipOrder.Rows[i].Cells[1].Value = Dt1.Rows[i]["Description"].ToString();
                        GrdPaySlipOrder.Rows[i].Cells[2].Value = Dt1.Rows[i]["ED"].ToString();
                        GrdPaySlipOrder.Rows[i].Cells[3].Value = Dt1.Rows[i]["Amount"].ToString();
                        GrdPaySlipOrder.Rows[i].Cells[4].Value = Dt1.Rows[i]["ShortName"].ToString();
                    }
                }

                if (GrdPaySlipOrder.RowCount > 1)
                {
                    SW.SWFormButtonStatus(this, "Update");
                }
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPaySlipOrder_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp1.Visible = false;
            //    LblInsertRow.Visible = false;
            //    if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 3)
            //    {
            //        for (int i = 0; i < GrdPaySlipOrder.RowCount - 1; i++)
            //        {
            //            String PERCENTAGE = Convert.ToString(GrdPaySlipOrder.CurrentRow.Cells[2].Value);
            //            Double Per = Convert.ToDouble(GrdPaySlipOrder.CurrentRow.Cells[3].Value);
            //            if (PERCENTAGE == "Percentage" && Per > 100.00)
            //            {
            //                MessageBox.Show("Percentage should be less than 100", CompanyName);
            //                GrdPaySlipOrder.CurrentRow.Cells[3].Value = 0.00;
            //            }

            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdPaySlipOrder_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (TxtElementCode.Text != "")
                //{
                    if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 0)
                    {
                        LblHelp1.Visible = true;
                    }
                    if (GrdPaySlipOrder.RowCount > 1)
                    {
                        LblDeleteRow.Visible = true;
                    }
                    else
                    {
                        LblDeleteRow.Visible = false;
                    }
                    LblInsertRow.Visible = true;
                //}
                if (Convert.ToString(GrdPaySlipOrder.CurrentRow.Cells[0].Value) == "" || GrdPaySlipOrder.CurrentRow.Cells[0].Value == null)
                {
                    GrdPaySlipOrder.CurrentRow.Cells[1].ReadOnly = true;
                    GrdPaySlipOrder.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdPaySlipOrder.CurrentRow.Cells[1].ReadOnly = false;
                    GrdPaySlipOrder.CurrentRow.Cells[2].ReadOnly = false;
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

        private void GrdPaySlipOrder_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
                if (GrdPaySlipOrder.CurrentCell.ColumnIndex == 3)
                {
                    for (int i = 0; i < GrdPaySlipOrder.RowCount - 1; i++)
                    {
                        String PERCENTAGE = Convert.ToString(GrdPaySlipOrder.CurrentRow.Cells[2].Value);
                        Double Per = Convert.ToDouble(GrdPaySlipOrder.CurrentRow.Cells[3].Value);
                        if (PERCENTAGE == "Percentage" && Per > 100.00)
                        {
                            MessageBox.Show("Percentage should be less than 100", CompanyName);
                            GrdPaySlipOrder.CurrentRow.Cells[3].Value = 0.00;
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

        private void GrdPaySlipOrder_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            e.ThrowException = false;
        }
    }
}
