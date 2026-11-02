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
    public partial class FrmRiskAnalysis : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        int _intIncNo;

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

        public FrmRiskAnalysis()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmRiskAnalysis_FormClosing(object sender, FormClosingEventArgs e)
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
                //e.Cancel = true;
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("TS", "Risk Analysis");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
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
                    DtData.Rows.Clear();
                    GrdRiskAnalysis.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    // TxtEntryNo.Focus();
                    FillGrid();
                    // CodeGen();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRiskAnalysis_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdRiskAnalysis);
                SW.SWRowHeaderNo(GrdRiskAnalysis);

                SW.SWGridColor(GrdSRiskAnalysis);
                SW.SWRowHeaderNo(GrdSRiskAnalysis);

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                FillGrid();
                TxtLocationCode.Focus();

                //TxtEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_RiskAnalysisHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                }
                TxtLocationCode.Focus();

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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                }
                //if (TxtEntryNo.Text == "")
                //{
                //    MessageBox.Show("Entry No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtEntryNo.Focus();
                //}
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdRiskAnalysis))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRiskAnalysis_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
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
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + txtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Area", typeof(string)));
            DtData.Columns.Add(new DataColumn("RiskDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rating", typeof(string)));
            DtData.Columns.Add(new DataColumn("MitigatingAction", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdRiskAnalysis.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Area"] = Convert.ToString(GrdRiskAnalysis.Rows[i].Cells[0].Value);
                DRow["RiskDescription"] = Convert.ToString(GrdRiskAnalysis.Rows[i].Cells[1].Value);
                DRow["Rating"] = Convert.ToString(GrdRiskAnalysis.Rows[i].Cells[2].Value);
                DRow["MitigatingAction"] = Convert.ToString(GrdRiskAnalysis.Rows[i].Cells[3].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.RiskAnalysis(TxtLocationCode.Text + TxtEntryNo.Text + "/" + txtAccYear.Text, TxtEntryDate.Text, txtAccYear.Text, TxtEntryNo.Text, TxtCustcode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text,
                       TxtOwner.Text, TxtProgNeedDate.Text, TxtApprovedDate.Text, TxtApprovedBy.Text, TxtLocationCode.Text, TxtConclusion.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdRiskAnalysis.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEntryNo.Focus();
                FillGrid();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSRiskAnalysis.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectRiskAnalysis("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSRiskAnalysis.Rows.Add();
                    GrdSRiskAnalysis.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSRiskAnalysis.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdSRiskAnalysis.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdSRiskAnalysis.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSRiskAnalysis.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "RiskAnalysis":
                        SW.SWComSearch("select distinct EntryNo,EntryDate,CustomerName,PartNo,PartName from Tbl_RiskAnalysisHd", "RiskAnalysis", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Desc", "CustomerName", "Customer Name", "partNo", "Part No", "PartName", "Part Name", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Part":
                         SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd ", "Part", "ItemCode", "ItemName", this, "", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "APPBY":
                        SW.SWComSearch("select Distinct EmployeeCode,EmployeeName  from TBL_EmployeeMaster", "APPBY", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("Select Distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "RiskAnalysis":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "Customer":
                        TxtCustcode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        TxtPartNo.Focus();
                        break;

                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        break;
                    case "APPBY":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectRiskAnalysis(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtOwner.Text = DS.Tables[0].Rows[0]["Owner"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                if (Convert.ToString(DS.Tables[0].Rows[0]["ProgNeedDate"]) == "")
                {
                    TxtProgNeedDate.Text = "";
                }
                else
                {
                    TxtProgNeedDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ProgNeedDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["ApprovedDate"]) == "")
                {
                    TxtApprovedDate.Text = "";
                }
                else
                {
                    TxtApprovedDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ApprovedDate"]).ToString("dd/MM/yyyy");
                }
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                TxtConclusion.Text = DS.Tables[0].Rows[0]["ConclusionbyCFT"].ToString();
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectRiskAnalysis(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdRiskAnalysis.Rows.Add();
                    GrdRiskAnalysis.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["Area"].ToString();
                    GrdRiskAnalysis.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["RiskDescription"].ToString();
                    GrdRiskAnalysis.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Rating"].ToString();
                    GrdRiskAnalysis.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MitigatingAction"].ToString();
                }
            }
        }

        private void FrmRiskAnalysis_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Risk Analysis", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Risk Analysis", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TblCtrlRiskAnalysis_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlRiskAnalysis.SelectedTab.Text == "Edit")
                {
                    GrdRiskAnalysis.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdRiskAnalysis.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSRiskAnalysis_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSRiskAnalysis.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSRiskAnalysis.CurrentCell.ColumnIndex == 5)
                    {
                        //FrmRiskAnalysis_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GrdSRiskAnalysis.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());

                        TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
                        txtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdSRiskAnalysis.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdSRiskAnalysis.CurrentRow.Cells[0].Value));
                        TblCtrlRiskAnalysis.SelectedTab = Add;
                        TxtEntryDate.Enabled = false;
                        DTP1.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSRiskAnalysis.CurrentCell.ColumnIndex == 6)
                    {
                        //FrmRiskAnalysis_Activated("", e);
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allow", CompanyName);
                        //    return;
                        //}

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteRiskAnalysis(Convert.ToString(GrdSRiskAnalysis.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSEntryNo.Clear();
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RiskAnalysis");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RiskAnalysis");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RiskAnalysis");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdSRiskAnalysis.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectRiskAnalysis(FrmView.listvar, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSRiskAnalysis.Rows.Add();
                            GrdSRiskAnalysis.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSRiskAnalysis.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSRiskAnalysis.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdSRiskAnalysis.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSRiskAnalysis.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                label19.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                label19.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProgNeedDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtProgNeedDate);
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

        private void TxtApprovedDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtApprovedDate);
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEntryDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtProgNeedDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtApprovedDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRiskAnalysis_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdRiskAnalysis);
        }

        private void GrdRiskAnalysis_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdRiskAnalysis);
        }

        private void GrdSRiskAnalysis_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSRiskAnalysis);
        }


        private void GrdSRiskAnalysis_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSRiskAnalysis);
        }



        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               // if (TxtLocationCode.Text != "")
               // {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                        FrmV.Show(this);
                    }
             //   }
                //else
                //{
                //    MessageBox.Show("location Should not be Empty");
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "&Save")
                {
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtCustcode.ReadOnly = true;
                }
                else
                {
                    TxtCustcode.ReadOnly = true;
                }

                lblhelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
              //  }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            
        }

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if(BtnSubmit.Text =="&Submit")
                {
                Callsearch("Customer");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                    FrmV.ShowDialog(this);
                }
                }
                else 
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
              //  if (TxtLocationCode.Text != "")
              //  {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                        FrmV.Show(this);
                    }
             //   }
                    //else
                    //{
                    //    MessageBox.Show("Location Should not be Empty");
                    //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    lblhelp1.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
                        

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }
                lblhelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
               // if (TxtLocationCode.Text != "")
            //     {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
               //  }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                FrmV.Show(this);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("APPBY");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Callsearch("APPBY");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                FrmV.Show(this);
                e.Handled = true;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRiskAnalysis_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                LblInsRow.Visible = true;
                LblDelRow.Visible = true;
                //int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRiskAnalysis, 0, 13);
                }
                else if ((int)e.KeyCode == (int)Keys.F2)
                {
                    if (GrdRiskAnalysis.Rows.Count > 0)
                    {

                        SW.STRowDelete(GrdRiskAnalysis);

                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRiskAnalysis.Rows.Insert(GrdRiskAnalysis.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdRiskAnalysis);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRiskAnalysis_Leave(object sender, EventArgs e)
        {
            LblInsRow.Visible = false;
            LblDelRow.Visible = false;
        }

        private void GrdRiskAnalysis_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            LblInsRow.Visible = true;
            LblDelRow.Visible = true;
        }

        private void TxtApprovedBy_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    label16.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtApprovedBy.ReadOnly = true;
                }
                else
                {
                    TxtApprovedBy.ReadOnly = true;
                }

                label16.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp2.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RiskAnalysis");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtLocationCode.ReadOnly = true;
                    lblhelp2.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedDate_Validated(object sender, EventArgs e)
        {
            if (TxtApprovedDate.Text.Length == 10)
            {
                if (Convert.ToDateTime(TxtApprovedDate.Text) > SW.SWDateNow())
                {
                    MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
                    TxtApprovedDate.Clear();
                }


            }
        }

        private void GrdRiskAnalysis_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSRiskAnalysis_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdSRiskAnalysis);
        }

        private void TxtPartNo_ImeModeChanged(object sender, EventArgs e)
        {

        }

        private void GrdRiskAnalysis_KeyPress(object sender, KeyPressEventArgs e)
        {
         

          
               //(e.KeyChar) = Char.ToUpper(e.KeyChar);

               //int row = GrdRiskAnalysis.Rows.Count;
               //if (row > 0)
               //{
               //    for (int i = 0; i < row; i++)
               //    {
               //        GrdSRiskAnalysis.Rows.Add();
               //        GrdSRiskAnalysis.Rows[i].Cells[0].Value = textBox1.Text;
                     

               //    }
               //}
           
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            //(e.KeyChar) = Char.ToUpper(e.KeyChar);
            //SW.SpaceValidate(textBox1, e);
        }

        private void GrdRiskAnalysis_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //TextBox tb = new TextBox();
            //int row=GrdRiskAnalysis.Rows.Count;
         
            //    if (row > 0)
            //   {
            //       for (int i = 0; i < row; i++)
            //       {
            //         string jobId = GrdRiskAnalysis.Rows[i].Cells[0].Value + string.Empty;
            //         textBox1.Text = jobId;
            //         tb.KeyPress += textBox1_KeyPress;
            //        }
            //   }
            }
           
    }
}

