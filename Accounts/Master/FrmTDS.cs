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
    public partial class FrmTDS : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, IncNo="";

        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;
        public FrmTDS()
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


        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                // DeleteTable();
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                //  DeleteTable();
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(string FlagType)
        {
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtTDSCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TDSTypeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Account", typeof(string)));
            DtData.Columns.Add(new DataColumn("Company", typeof(string)));
            DtData.Columns.Add(new DataColumn("Firm", typeof(string)));
            DtData.Columns.Add(new DataColumn("Individual", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdTDS.RowCount - 1; i++)
            {

                DRow = DtData.NewRow();
                DRow["TDSTypeCode"] = Convert.ToString(com);
                DRow["Account"] = Convert.ToString(GrdTDS.Rows[i].Cells[0].Value);
                DRow["Company"] = Convert.ToString(GrdTDS.Rows[i].Cells[2].Value);
                DRow["Firm"] = Convert.ToString(GrdTDS.Rows[i].Cells[3].Value);
                DRow["Individual"] = Convert.ToString(GrdTDS.Rows[i].Cells[4].Value);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.TDSMaster(TxtTDSCode.Text, TxtTDSName.Text, TxtEffectiveDate.Text, IncNo, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate);


            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FillGrid();
                SW.SetFunctionalrights("Accounts", "TDS");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtTDSCode.Focus();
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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                    GrdTDS.Rows.Clear();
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
                    SW.SetFunctionalrights("Accounts", "TDS");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdTDS.Rows.Clear();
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
                TxtSTDSCode.Clear();
                //GrdSTDS.Rows.Clear();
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
            switch (_strOpt)
            {
                case "TDS":
                    SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName from Tbl_TDSHd", "TDS", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Account":
                    SW.SWComSearch("select distinct AccCode,AccName  from Tbl_Account", "Account", "AccCode", "AccName", this, "", "Account Code", "Account Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Account1":
                    SW.SWComSearch("select distinct TDSTypeCode,TDSTypeName  from Tbl_TDSCategory", "Account1", "TDSTypeCode", "TDSTypeName", this, "", "TDS Type Code", "TDS Type Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "TDS":
                    TxtSTDSCode.Text = FrmView.listvar;

                    break;

                case "Account1":
                    TxtTDSCode.Text = FrmView.listvar;
                    TxtTDSName.Text = FrmView.ListSubVar;
                    break;

                case "Account":
                    int RowCount = GrdTDS.RowCount;
                    if ((GrdTDS.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdTDS, FrmView.listvar, 0))
                        {
                            RowCount = GrdTDS.RowCount;
                            GrdTDS.Rows.Add();
                            GrdTDS.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdTDS.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;

                            //GrdTDS.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            //GrdTDS.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                            //GrdTDS.Rows[RowCount - 1].Cells[4].Value = Convert.ToDateTime(FrmView.ListSubVar2);
                            GrdTDS.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdTDS.CurrentCell = GrdTDS.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdTDS, FrmView.listvar, 0))
                        {
                            GrdTDS.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdTDS.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            //GrdTDS.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            //GrdTDS.CurrentRow.Cells[3].Value = Convert.ToDateTime(FrmView.ListSubVar2);
                            GrdTDS.CurrentRow.Cells[2].Selected = true;
                            GrdTDS.CurrentCell = GrdTDS.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Account Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
            }
        }
        private void FillGrid()
        {
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.SelectTDSMaster("", "Fill");
            if (dtf.Rows.Count > 0)
            {

                GrdSTDS.AutoGenerateColumns = false;
                GrdSTDS.DataSource = dtf;
                SW.SWRowHeaderNo(GrdSTDS);
            }
            else
            {
                GrdSTDS.AutoGenerateColumns = false;
                GrdSTDS.DataSource = dtf;
                GrdSTDS.Refresh();
            }

                /*for (int i = 0; i < dtf.Rows.Count; i++)
                {
                    GrdSTDS.Rows.Add();

                    GrdSTDS.Rows[i].Cells[0].Value = dtf.Rows[i]["TDSTypeCode"].ToString();
                    GrdSTDS.Rows[i].Cells[1].Value = dtf.Rows[i]["TDSTypeName"].ToString();
                }*/
            
        }


        private void FillGrid1()
        {
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.SelectTDSMaster("", "ShowAll");
            if (dtf.Rows.Count > 0)
            {

                GrdSTDS.AutoGenerateColumns = false;
                GrdSTDS.DataSource = dtf;
                SW.SWRowHeaderNo(GrdSTDS);
 
            }
            else
            {
                GrdSTDS.AutoGenerateColumns = false;
                GrdSTDS.DataSource = dtf;
                GrdSTDS.Refresh();
            }
        }

        public void DisplayDtTable(String TDSTypeCode, String Type)
        {
            GrdTDS.Rows.Clear();
            string Account = Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value);
            string Company = Convert.ToString(GrdSTDS.CurrentRow.Cells[1].Value);
            string Firm = Convert.ToString(GrdSTDS.CurrentRow.Cells[2].Value);
            string Individual = Convert.ToString(GrdSTDS.CurrentRow.Cells[3].Value);
            DataTable dtdisp = new DataTable();
            dtdisp = BL.SelectTDSMaster(Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value), "SelectDt");
            if (dtdisp.Rows.Count > 0)
            {
                for (int i = 0; i < dtdisp.Rows.Count; i++)
                {
                    GrdTDS.Rows.Add();
                    GrdTDS.Rows[i].Cells[0].Value = dtdisp.Rows[i]["Account"].ToString();
                    GrdTDS.Rows[i].Cells[1].Value = SW.SWGet_Name("AccName", "Tbl_Account", "AccCode",Convert.ToString(GrdTDS.Rows[i].Cells[0].Value));
                    GrdTDS.Rows[i].Cells[2].Value = dtdisp.Rows[i]["Company"].ToString();
                    GrdTDS.Rows[i].Cells[3].Value = dtdisp.Rows[i]["Firm"].ToString();
                    GrdTDS.Rows[i].Cells[4].Value = dtdisp.Rows[i]["Individual"].ToString();
                }
            }
        }

        public void DisplayHeaderTable(String TDSTypeCode, String FlagType)
        {
            //DataTable dt1 = new DataTable();
            //dt1 = BL.SelectTDSMaster(Convert.ToString(GrdTDS.Rows[i].Cells[0].Value), "AccName");
            //if (dt1.Rows.Count > 0)
            //{
            //    for (int k = 0; k < dt1.Rows.Count; k++)
            //    {
            //        //GrdTDS.Rows.Add();
            //        string accname = dt1.Rows[0]["AccName"].ToString();
            //        GrdTDS.Rows[k].Cells[1].Value = accname;
            //    }
            //}
            DataTable dt = new DataTable();
            dt = BL.SelectTDSMaster(TDSTypeCode, "SelectHd");
            if (dt.Rows.Count > 0)
            {
                TxtTDSCode.Text = dt.Rows[0]["TDSTypeCode"].ToString();
                TxtTDSName.Text = dt.Rows[0]["TDSTypeName"].ToString();
                TxtEffectiveDate.Text = Convert.ToDateTime(dt.Rows[0]["EffectiveFrom"]).ToString();
            }
        }


        private void TxtSAccountType_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Depreciation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
                    FrmV.ShowDialog(this);
                    // e.Handled = true;
                }
                // e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void FrmCashBank_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdTDS);
                SW.SWGridColor(GrdSTDS);
                SW.SWRowHeaderNo(GrdTDS);
                SW.SWRowHeaderNo(GrdSTDS);
                StrAction = "Save";
                SW.SetFunctionalrights("Accounts", "TDS");
                FillGrid();
                SW.SWFormButtonStatus(this, "Save");
                TxtTDSCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TpCash_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpCash.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Accounts", "TDS");
                    //GrdSTDS.Rows.Clear();
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdTDS.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashBank_KeyPress(object sender, KeyPressEventArgs e)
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCashBank_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "TDS");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void GrdCash_CellContentClick(object sender, DataGridViewCellEventArgs e)
        //{
        //    try
        //    {
        //        if (GrdTDS.CurrentCell.ColumnIndex == 0)
        //        {
        //            Callsearch("Account");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
        //            FrmV.ShowDialog(this);
        //        }

        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}



        private void FrmCashBank_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Depreciation Mapping", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Depreciation Mapping", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        //private void TxtPerCentage_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    //SW.SWNumeric(TxtPerCentage.Text, e);
        //    //if (StrAction == "Update")
        //    //{
        //    //    e.Handled = true;
        //    //}
        //}

        private void TxtCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Account1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
                    FrmV.ShowDialog(this);
                    // e.Handled = true;
                }
                // e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCash_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdTDS.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
                        FrmV.Show(this);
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

        //private void GrdCash_CellEnter_1(object sender, DataGridViewCellEventArgs e)
        //{
        //    try
        //    {
        //        if (GrdTDS.CurrentCell.ColumnIndex == 0 || GrdTDS.CurrentCell.ColumnIndex == 3)
        //        {
        //            LblGrdF1Help.Visible = true;
        //        }
        //        else
        //        {
        //            LblGrdF1Help.Visible = false;
        //        }
        //        if (Convert.ToString(GrdTDS.CurrentRow.Cells[0].Value) == "" || Convert.ToString(GrdTDS.CurrentRow.Cells[0].Value) == null)
        //        {
        //            GrdTDS.CurrentRow.Cells[0].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[1].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[2].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[3].ReadOnly = true;

        //        }
        //        else
        //        {
        //            GrdTDS.CurrentRow.Cells[0].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[1].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[2].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[3].ReadOnly = true;

        //        }
        //        if (StrAction == "Update")
        //        {
        //            GrdTDS.CurrentRow.Cells[2].ReadOnly = true;
        //            GrdTDS.CurrentRow.Cells[3].ReadOnly = true;
        //        }

        //        LblRowInsert.Visible = true;
        //        if (GrdTDS.RowCount > 1)
        //        {
        //            LblDeleteF2.Visible = true;
        //        }
        //        else
        //        {
        //            LblDeleteF2.Visible = false;
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void TxtCategory_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTDSCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_DepreciationMaster", "CategoryName", TxtTDSCode.Text) == false)
                        {
                            TxtTDSCode.Text = "";
                            TxtTDSCode.Focus();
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



        private void GrdSCashBank_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSTDS);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCashBank_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSTDS);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void GrdCash_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        //{
        //    try
        //    {
        //        if (GrdTDS.CurrentCell.ColumnIndex == 0)
        //        {
        //            Callsearch("Account");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DepreciationMap");
        //            FrmV.Show(this);
        //        }

        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void TxtTDSCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Account1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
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

        private void TxtTDSCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblhp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtTDSCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblhp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtTDSCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Account1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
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

        private void TxtTDSName_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTDSName.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtTDSName.Text)))
                    {
                        TxtTDSName.Text = "";
                        //TxtCessPer1.Text = "";
                        TxtTDSName.Focus();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEffectiveDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDS_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTDS);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDS_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdTDS);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDS_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblGrdF1Help.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDS_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblGrdF1Help.Visible = false;
                LblRowInsert.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDS_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdTDS, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdTDS.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
                        FrmV.Show(this);
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdTDS);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdTDS.Rows.Insert(GrdTDS.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdTDS);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTDS_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdTDS.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Account");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
                        FrmV.Show(this);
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

        private void GrdTDS_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdTDS.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Account");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
                    FrmV.Show(this);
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

        private void TxtSTDSCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TDS");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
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

        private void TxtSTDSCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSTDSCode, LblEditF1, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTDSCode_Leave(object sender, EventArgs e)
        {

            try
            {
                LblEditF1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTDSCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("TDS");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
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

        private void TxtSTDSCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TDS");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TDSMaster");
                    FrmV.ShowDialog(this);
                    // e.Handled = true;
                }
                // e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSTDSCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTDSCode.Text != "")
                {
                    con = SW.SwotConnection();
                    DataTable dtt = new DataTable();
                    dtt = BL.SelectTDSMaster(TxtSTDSCode.Text, "SelectHd");
                    //GrdSTDS.Rows.Clear();
                    if (dtt.Rows.Count > 0)
                    {
                        GrdSTDS.AutoGenerateColumns = false;
                        GrdSTDS.DataSource = dtt;
                        SW.SWRowHeaderNo(GrdSTDS);

                        //for (int i = 0; i < dtt.Rows.Count; i++)
                        //{
                        //    GrdSTDS.Rows.Add();
                        //    GrdSTDS.Rows[i].Cells[0].Value = dtt.Rows[i]["TDSTypeCode"].ToString();
                        //    GrdSTDS.Rows[i].Cells[1].Value = dtt.Rows[i]["TDSTypeName"].ToString();
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSTDS_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSTDS.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Accounts", "TDS");
                        //FrmCashBank_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string Receipt = Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value);
                        TxtTDSName.Text = Convert.ToString(GrdSTDS.CurrentRow.Cells[1].Value);
                        TxtTDSCode.Text = Receipt;
                        DisplayDtTable(Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplayHeaderTable(Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value), "SelectHd");
                        TpCash.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSTDS.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Accounts", "TDS");
                        //FrmCashBank_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectTDSMaster(Convert.ToString(GrdSTDS.CurrentRow.Cells[0].Value), "Delete");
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

        protected override void OnKeyDown(KeyEventArgs e)
        {
            SW.TapChangeEvent(TpCash, e);
            base.OnKeyDown(e);

        }

        private void TxtEffectiveDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEffectiveDate);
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

      

        
        
        

     
            
        
    


