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
    public partial class FrmElementCalcFix : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmElementCalcFix()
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

        

        private void FrmElementCalcFix_KeyPress(object sender, KeyPressEventArgs e)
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
            switch (_strOpt)
            {
                case "ElementCode":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster WHERE ElementCode NOT IN (Select ElementCode from Tbl_ElementCalcFixHd) ", "ElementCode", "ElementCode", "Description", this, "WHERE", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "GrdElementCode":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster", "GrdElementCode", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "GrdElementCalc":
                    SW.SWComSearch("select distinct A.ElementCode,B.Description,A.RevisionNo from Tbl_ElementCalcFixDtRevi A,Tbl_PayElementMaster B Where A.ElementCode=B.ElementCode", "GrdElementCalc", "A.ElementCode", "B.Description", this, "where", "Element Code", "Element Name", "Asc", "A.RevisionNo", "RevisionNo", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ElementCode":
                    TxtElementCode.Text = FrmView.listvar;
                    txtElementName.Text = FrmView.ListSubVar;
                    break;
                case "GrdElementCalc":
                    TxtSElementCode.Text=FrmView.listvar;
                    TxtSElementName.Text=SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", FrmView.listvar);
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    StrSql = "select distinct ElementCode,RevisionNo from Tbl_ElementCalcFixDtRevi Where ElementCode='" + FrmView.listvar + "' and RevisionNo='" + FrmView.ListSubVar1 + "'";
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        //GrdSElementCode.Rows.Clear();
                        while (TheReader.Read())
                        {
                            //GrdSElementCode.Rows.Add();
                            //GrdSElementCode.Rows[row].Cells[0].Value = TheReader["ElementCode"].ToString();
                            //GrdSElementCode.Rows[row].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TheReader["ElementCode"].ToString());
                            //GrdSElementCode.Rows[row].Cells[2].Value = TheReader["RevisionNo"].ToString();
                            //row += 1;
                            DataTable Dt1 = new DataTable();
                            GrdSElementCode.AutoGenerateColumns = false;
                            GrdSElementCode.DataSource = Dt1;


                        }
                    }
                    break;
                case "GrdElementCode":
                    int RowCount = GrdElementCalcFix.RowCount;
                    if ((GrdElementCalcFix.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdElementCalcFix, FrmView.listvar, 0))
                        {
                            RowCount = GrdElementCalcFix.RowCount;
                            GrdElementCalcFix.Rows.Add();
                            GrdElementCalcFix.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdElementCalcFix.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("Already Exist", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdElementCalcFix, FrmView.listvar, 0))
                        {
                            RowCount = GrdElementCalcFix.RowCount;
                            GrdElementCalcFix.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdElementCalcFix.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("Already Exist", SW.strCompanyName);
                            return;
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

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevisionNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevisionDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ElementCode1", typeof(String)));
            DtData.Columns.Add(new DataColumn("PerAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("EligibleAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActEarned", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("Plusorminus", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdElementCalcFix.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ElementCode"] = Convert.ToString(TxtElementCode.Text);
                DRow["RevisionNo"] = Convert.ToString(txtRevisionNo.Text);
                DRow["RevisionDate"] = Convert.ToString(txtRevisionDate.Text);
                DRow["ElementCode1"] = Convert.ToString(GrdElementCalcFix.Rows[i].Cells[0].Value);
                DRow["PerAmount"] = Convert.ToString(GrdElementCalcFix.Rows[i].Cells[2].Value);
                DRow["Amount"] = Convert.ToString(GrdElementCalcFix.Rows[i].Cells[3].Value);
                DRow["EligibleAmount"] = Convert.ToString(GrdElementCalcFix.Rows[i].Cells[4].Value);
                DRow["ActEarned"] = Convert.ToString(GrdElementCalcFix.Rows[i].Cells[5].Value);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["Plusorminus"] = Convert.ToString(GrdElementCalcFix.Rows[i].Cells[6].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String StrRevionFlag="";
            if (chkRevision.Checked == true)
            {
                StrRevionFlag = "1";

            }
            else
            {
                StrRevionFlag = "0";
            }
            dt = BL.ElementCalculation(TxtElementCode.Text, StrRevionFlag.ToString(), txtRevisionNo.Text, txtRevisionDate.Text, 
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),TxtEligibleAmount.Text,Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdElementCalcFix.Rows.Clear();
                SW.SetFunctionalrights("HR", "Element Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtElementCode.Focus();
                FillGrid();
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
                if (StrAction == "Update")
                {
                    int MaxRev = SW.SWGetMaxCode("Tbl_ElementCalcFixDtRevi", "RevisionNo", TxtElementCode.Text, "ElementCode", "", "");
                    int txtRev = Convert.ToInt32(txtRevisionNo.Text);
                    if ((MaxRev-1) > txtRev)
                    {
                        MessageBox.Show(" Select Latest Revision No For Updation, Updation Cancelled", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                if (TxtElementCode.Text == "")
                {
                    MessageBox.Show("Element Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtElementCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdElementCalcFix))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }

                            chkRevision.Visible = false;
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
                    SW.SetFunctionalrights("HR", "Element Calculation");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdElementCalcFix.Rows.Clear();
                    StrAction = "Save";
                    TxtElementCode.Focus();
                    chkRevision.Visible = false;
                    grpRevision.Visible = false;
                    txtRevisionNo.Visible = false;
                    txtRevisionDate.Visible = false;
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

        private void TxtSCalenderYear_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LeaveCalenderYear");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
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

        private void TxtSCalenderYear_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSElementCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCalenderYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("LeaveCalenderYear");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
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

        private void TxtSCalenderYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LeaveCalenderYear");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LeaveCalenderYear");
                    FrmV.ShowDialog(this);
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

        private void TxtSCalenderYear_Leave(object sender, EventArgs e)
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

        private void TxtSCalenderYear_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSElementCode.Text != "")
            //    {
            //        con = SW.SwotConnection();
            //        con.Open();
            //        cmd = new SqlCommand("Select Distinct LeaveCalanderYear From Tbl_LeaveCalender Where LeaveCalanderYear='" + TxtSElementCode.Text + "'", con);
            //        TheReader = cmd.ExecuteReader();
            //        int row = 0;
            //        if (TheReader.HasRows)
            //        {
            //            GrdSElementCode.Rows.Clear();
            //            while (TheReader.Read())
            //            {
            //                GrdSElementCode.Rows.Add();
            //                GrdSElementCode.Rows[row].Cells[0].Value = TheReader["LeaveCalanderYear"].ToString();
            //                row += 1;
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
            //finally
            //{
            //    TheReader.Close();
            //    con.Close();
            //}
        }

        private void TbCtrlLeaveCalender_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlLeaveCalender.SelectedTab.Text == "Edit")
                {
                    //FillGrid();
                    chkRevision.Visible = true;
                    grpRevision.Visible = false;
                    txtRevisionNo.Visible = false;
                    txtRevisionDate.Visible = false;
                    //txtRevisionNo.Clear();
                    //txtRevisionDate.Clear();
                    //TxtElementCode.Clear();
                    //txtElementName.Clear();
                    //TxtSElementCode.Clear();
                    //TxtSElementName.Clear();
                    //GrdElementCalcFix.Rows.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                    }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        chkRevision.Visible = false;
                        StrAction = "Save";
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
            finally
            {
                //TheReader.Close();
                //con.Close();
                //TxtSElementCode.Focus();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSElementCode.Clear();
                TxtSElementName.Clear();
                GrdSElementCode.AutoGenerateColumns = false;
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }        

        private void GrdSLeaveCalender_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSElementCode);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSLeaveCalender_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSElementCode);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHtTable(String ElementCode, String RevisionNo, String Type)
        {
            try
            {
                DataTable Dt1 = new DataTable();
                Dt1 = BL.SelectElementCalculation(ElementCode, RevisionNo, Type);
                if (Dt1.Rows.Count > 0)
                {

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String ElementCode,String RevisionNo, String Type)
        {
            try
            {
                GrdElementCalcFix.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectElementCalculation(TxtElementCode.Text, RevisionNo, Type);
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdElementCalcFix.Rows.Add();
                        GrdElementCalcFix.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ElementCode1"].ToString();
                        GrdElementCalcFix.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", SelectDtData.Rows[i]["ElementCode1"].ToString());
                        GrdElementCalcFix.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["PerAmount"].ToString();
                        GrdElementCalcFix.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
                        GrdElementCalcFix.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["EligibleAmount"].ToString();
                        GrdElementCalcFix.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["ActEarned"].ToString();
                        GrdElementCalcFix.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["Plusorminus"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdSElementCode.Rows.Clear();
            DataTable Dt1 = new DataTable();
            Dt1 = BL.SelectElementCalculation("", "", "EditFill");
            if (Dt1.Rows.Count > 0)
            {
                //for (int i = 0; i < Dt1.Rows.Count; i++)
                //{
                //    GrdSElementCode.Rows.Add();
                //    GrdSElementCode.Rows[i].Cells[0].Value = Dt1.Rows[i]["ElementCode"].ToString();
                //    GrdSElementCode.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", Dt1.Rows[i]["ElementCode"].ToString());
                //    GrdSElementCode.Rows[i].Cells[2].Value = Dt1.Rows[i]["RevisionNo"].ToString();

                //}
                GrdSElementCode.AutoGenerateColumns = false;
                GrdSElementCode.DataSource = Dt1;
            }
        }
        private void FillGrid1()
        {
            
            DataTable Dt1 = new DataTable();
            Dt1 = BL.SelectElementCalculation("", "", "EditFill1");
            if (Dt1.Rows.Count > 0)
            {
                
                GrdSElementCode.AutoGenerateColumns = false;
                GrdSElementCode.DataSource = Dt1;
            }
        }

        private void TxtElementCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_ElementCalcFixHd", "ElementCode", TxtElementCode.Text) == false)
                        {
                            TxtElementCode.Clear();
                            txtElementName.Clear();
                            TxtElementCode.Focus();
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

        private void TxtElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update"))
                {
                    Callsearch("ElementCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
                    FrmV.ShowDialog(this);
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

        private void GrdElementCalcFix_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (GrdElementCalcFix.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("GrdElementCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        
        private void TxtElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ElementCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        private void TxtElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ElementCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        private void FrmElementCalcFix_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdElementCalcFix);
                SW.SWRowHeaderNo(GrdElementCalcFix);
                SW.SWGridColor(GrdSElementCode);
                SW.SWRowHeaderNo(GrdSElementCode);
                SW.SetFunctionalrights("HR", "Element Calculation");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtElementCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmElementCalcFix_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Element Calculation");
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

        private void GrdElementCalcFix_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (GrdElementCalcFix.CurrentCell.ColumnIndex == 0)
                    {
                        LblHelp1.Visible = true;
                    }
                    if (GrdElementCalcFix.RowCount > 1)
                    {
                        LblDeleteRow.Visible = true;
                    }
                    else
                    {
                        LblDeleteRow.Visible = false;
                    }
                    LblInsertRow.Visible = true;
                }
                if (Convert.ToString(GrdElementCalcFix.CurrentRow.Cells[0].Value) == "" || GrdElementCalcFix.CurrentRow.Cells[0].Value == null)
                {
                    GrdElementCalcFix.CurrentRow.Cells[1].ReadOnly = true;
                    GrdElementCalcFix.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdElementCalcFix.CurrentRow.Cells[1].ReadOnly = false;
                    GrdElementCalcFix.CurrentRow.Cells[2].ReadOnly = false;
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

        private void GrdElementCalcFix_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    LblHelp1.Visible = false;
            //    LblInsertRow.Visible = false;
            //    if (GrdElementCalcFix.CurrentCell.ColumnIndex == 2 || GrdElementCalcFix.CurrentCell.ColumnIndex == 3 || GrdElementCalcFix.CurrentCell.ColumnIndex == 4)
            //    {
            //      for (int i = 0; i < GrdElementCalcFix.RowCount - 1; i++)
            //      {
            //           String PERCENTAGE=Convert.ToString(GrdElementCalcFix.CurrentRow.Cells[2].Value);
            //           Double Per=Convert.ToDouble(GrdElementCalcFix.CurrentRow.Cells[3].Value);
            //           if (PERCENTAGE == "Percentage" && Per>100.00)
            //            {
            //                MessageBox.Show("Percentage should be less than 100",CompanyName);
            //                GrdElementCalcFix.CurrentRow.Cells[3].Value = 0.00;
            //            }
                     
            //      }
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

        private void GrdElementCalcFix_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdElementCalcFix, 0, 13);
                }
                if (TxtElementCode.Text != "")
                {
                    if (e.KeyCode == Keys.F1)
                    {
                        if (GrdElementCalcFix.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("GrdElementCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (e.KeyCode == Keys.F2)
                    {
                        SW.STRowDelete(GrdElementCalcFix);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdElementCalcFix.Rows.Insert(GrdElementCalcFix.CurrentRow.Index, DataGrid);
                    }
                }
                SW.SWRowHeaderNo(GrdElementCalcFix);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdElementCalcFix_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (GrdElementCalcFix.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GrdElementCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        private void GrdElementCalcFix_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdElementCalcFix);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSElementCode_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSElementCode.CurrentCell.ColumnIndex == 3)
                    {
                        FrmElementCalcFix_Activated("", e);
                        SW.SetFunctionalrights("HR", "Element Calculation");
                        StrAction = "Update";
                        TxtElementCode.Text = Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value);
                        String RevisionNo = Convert.ToString(GrdSElementCode.CurrentRow.Cells[2].Value);
                        String ReviDate;                      
                        DataTable Dt1 = new DataTable();
                        Dt1 = BL.SelectGetTable("RevisionDate", "Tbl_ElementCalcFixDtRevi", "ElementCode", TxtElementCode.Text, "RevisionNo",RevisionNo, "", "", "", "", "", "", "Select");
                        ReviDate = Dt1.Rows[0]["RevisionDate"].ToString();
                        txtRevisionNo.Text = RevisionNo;
                        txtRevisionDate.Text = (Convert.ToDateTime(ReviDate).ToString("dd/MM/yyyy"));
                        Dt1 = BL.SelectGetTable("Description", "Tbl_PayElementMaster", "ElementCode", Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "", "Select");
                        txtElementName.Text = Dt1.Rows[0]["Description"].ToString();
                        Dt1 = BL.SelectGetTable("EligibleAmount", "Tbl_ElementCalcFixHd", "ElementCode", Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "", "Select");
                        TxtEligibleAmount.Text = Dt1.Rows[0]["EligibleAmount"].ToString();


                        DisplayDtTable(TxtElementCode.Text, RevisionNo, "SelectDt");
                        TbCtrlLeaveCalender.SelectedTab = Add;
                        GrdElementCalcFix.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        TxtEligibleAmount.ReadOnly = false;
                    }
                    else if (GrdSElementCode.CurrentCell.ColumnIndex == 4)
                    {
                        FrmElementCalcFix_Activated("", e);
                        SW.SetFunctionalrights("HR", "Element Calculation");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectElementCalculation(Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value),"","Delete");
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
                            chkRevision.Visible = false;
                            grpRevision.Visible = false;
                            txtRevisionNo.Visible = false;
                            txtRevisionDate.Visible = false;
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

        private void chkRevision_CheckedChanged(object sender, EventArgs e)
        {
             try
            {
                if (StrAction == "Update")
                {
                    if (chkRevision.Checked == true)
                    {
                        chkRevision.Visible = true;
                        grpRevision.Visible = true;
                        txtRevisionNo.Visible = true;
                        txtRevisionDate.Visible = true;
                        int count = 0;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        SqlCommand cmd = new SqlCommand("Select Max(RevisionNo) as 'RevisionNo' From Tbl_ElementCalcFixDtRevi Where ElementCode='" + TxtElementCode.Text + "'", con);
                        SqlDataReader dr;
                        dr = cmd.ExecuteReader();

                        while (dr.Read())
                        {
                            if (dr["RevisionNo"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(dr["RevisionNo"].ToString());
                                count += 1;
                                        }
                        }
                        txtRevisionNo.Text = count.ToString();
                        dr.Close();
                        con.Close();
                        txtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        grpRevision.Visible = false;
                        txtRevisionNo.Visible = false;
                        txtRevisionDate.Visible = false;
                        String ReviDate;
                        String RevisionNo = Convert.ToString(GrdSElementCode.CurrentRow.Cells[2].Value);
                      //  String ReviDate = SW.SWGetTblFld("RevisionDate", "Tbl_ElementCalcFixDtRevi", "ElementCode", TxtElementCode.Text, "RevisionNo", RevisionNo, "", "");
                        DataTable Dt1 = new DataTable();
                        Dt1 = BL.SelectGetTable("RevisionDate", "Tbl_ElementCalcFixDtRevi", "ElementCode", TxtElementCode.Text, "RevisionNo", RevisionNo, "", "", "", "", "", "", "Select");
                        ReviDate = Dt1.Rows[0]["RevisionDate"].ToString();
                        txtRevisionNo.Text = RevisionNo;
                        txtRevisionDate.Text = (Convert.ToDateTime(ReviDate).ToString("dd/MM/yyyy"));
                        //txtRevisionNo.Clear();
                        //txtRevisionDate.Clear();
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

        private void TxtSElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GrdElementCalc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        private void TxtSElementCode_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSElementCode.Text != "")
            //    {
            //        con = SW.SwotConnection();
            //        con.Open();
            //        cmd = new SqlCommand("SELECT ElementCode,RevisionNo FROM Tbl_ElementCalcFixDtRevi Where ElementCode='" + TxtSElementCode.Text + "'", con);
            //        TheReader = cmd.ExecuteReader();
            //        int row = 0;
            //        if (TheReader.HasRows)
            //        {
            //            GrdSElementCode.Rows.Clear();
            //            while (TheReader.Read())
            //            {
            //                GrdSElementCode.Rows.Add();
            //                GrdSElementCode.Rows[row].Cells[0].Value = TheReader["ElementCode"].ToString();
            //                GrdSElementCode.Rows[row].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TheReader["ElementCode"].ToString());
            //                GrdElementCalcFix.Rows[row].Cells[0].Value = TheReader["RevisionNo"].ToString();
            //                row += 1;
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
            //finally
            //{
            //    TheReader.Close();
            //    con.Close();
            //}
            DataTable Dt1 = new DataTable();
            GrdSElementCode.AutoGenerateColumns = false;
            GrdSElementCode.DataSource = Dt1;
        }

        private void TxtSElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GrdElementCalc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        private void TxtSElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GrdElementCalc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementCalc");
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

        private void TxtSElementCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblEleHlp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSElementCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblEleHlp.Visible = true;
                SW.VisibleF1Hlp(TxtSElementCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtElementCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lbhelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtElementCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lbhelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdElementCalcFix_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdElementCalcFix.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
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

        private void GrdElementCalcFix_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
                if (GrdElementCalcFix.CurrentCell.ColumnIndex == 3)
                {
                    for (int i = 0; i < GrdElementCalcFix.RowCount - 1; i++)
                    {
                        String PERCENTAGE = Convert.ToString(GrdElementCalcFix.CurrentRow.Cells[2].Value);
                        Double Per = Convert.ToDouble(GrdElementCalcFix.CurrentRow.Cells[3].Value);
                        if (PERCENTAGE == "Percentage" && Per > 100.00)
                        {
                            MessageBox.Show("Percentage should be less than 100", CompanyName);
                            GrdElementCalcFix.CurrentRow.Cells[3].Value = 0.00;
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

        private void TxtEligibleAmount_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtEligibleAmount.Text,e);
        }

        private void FrmElementCalcFix_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Element Calculation Fixing", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Element Calculation Fixing", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
    }
}
