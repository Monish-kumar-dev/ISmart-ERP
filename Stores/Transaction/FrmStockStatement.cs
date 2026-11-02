using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmStockStatement : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        int _intIncNo;
        String StrAction, ErrorResult;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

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

        public FrmStockStatement()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocCode.Text != "")
                    {
                        TxtAccYear.Text = MdlAuto.StrAccYearNew;
                        _intIncNo = SW.SWGetMaxCode("Tbl_StockStatementHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocCode.Text);
                        TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocation":
                        if (!string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            String query = "SELECT A.LocationCode,B.LocationName FROM Tbl_StockStatementHd A,Tbl_Location B where A.LocationCode=B.LocationCode and A.EntryNo = '" + TxtSEntryNo.Text + "' and A.EntryDate Between Convert(datetime,'" + TxtSFromDate.Text + "',103) and Convert(datetime,'" + TxtSToDate.Text + "',103)";
                            SW.SWComSearch(query, "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            String query = "SELECT A.LocationCode,B.LocationName FROM Tbl_StockStatementHd A,Tbl_Location B where A.LocationCode=B.LocationCode and A.EntryDate Between Convert(datetime,'" + TxtSFromDate.Text + "',103) and Convert(datetime,'" + TxtSToDate.Text + "',103)";
                            SW.SWComSearch(query, "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SEntry":
                        if (!string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            String query = "SELECT A.EntryNo,A.EntryDate FROM Tbl_StockStatementHd A where A.LocationCode = '" + TxtSLocCode.Text + "' and A.EntryDate Between Convert(datetime,'" + TxtSFromDate.Text + "',103) and Convert(datetime,'" + TxtSToDate.Text + "',103)";
                            SW.SWComSearch(query, "SEntry", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            String query = "SELECT A.EntryNo,A.EntryDate FROM Tbl_StockStatementHd A where A.EntryDate Between Convert(datetime,'" + TxtSFromDate.Text + "',103) and Convert(datetime,'" + TxtSToDate.Text + "',103)";
                            SW.SWComSearch(query, "SEntry", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", " ", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "SEntry":
                        TxtSEntryNo.Text = FrmView.listvar;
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtFrom.Text == "" || TxtTo.Text == "")
            {
                MessageBox.Show("From & To Date Should Be Must");
                return;
            }

            DataTable DtLocation = new DataTable();
            DataRow DRows = null;
            DtLocation = new DataTable();
            DtLocation.Columns.Add(new DataColumn("LocationCode", typeof(String)));

            string str = TxtLocCode.Text;
            DRows = DtLocation.NewRow();
            DRows["LocationCode"] = str;
            DtLocation.Rows.Add(DRows);
            dt1 = DtLocation;

            dt.Rows.Clear();
            dt = BL.SelectStockStatement(TxtLocCode.Text, "", TxtFrom.Text, TxtTo.Text, "All", dt1);
            flxGrdRej.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                flxGrdRej.Rows.Count = 1;
                flxGrdRej.Cols.Count = 14;

                int j = 0;
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    flxGrdRej.Rows.Add();
                    flxGrdRej[i + 1, 1] = dt.Rows[j]["ItemCode"].ToString();
                    flxGrdRej[i + 1, 2] = dt.Rows[j]["ItemName"].ToString();
                    flxGrdRej[i + 1, 3] = dt.Rows[j]["Uom"].ToString();
                    flxGrdRej[i + 1, 4] = dt.Rows[j]["ItemStock"];
                    flxGrdRej[i + 1, 5] = dt.Rows[j]["MainSt"];
                    flxGrdRej[i + 1, 6] = dt.Rows[j]["ScStk"];
                    flxGrdRej[i + 1, 7] = dt.Rows[j]["RejToSup"];
                    flxGrdRej[i + 1, 8] = dt.Rows[j]["WipStk"];
                    flxGrdRej[i + 1, 9] = dt.Rows[j]["ScrapStk"];
                    flxGrdRej[i + 1, 10] = dt.Rows[j]["ReworkStkStk"];
                    flxGrdRej[i + 1, 11] = dt.Rows[j]["ClosingStk"];
                    flxGrdRej[i + 1, 12] = dt.Rows[j]["Rate"];
                    flxGrdRej[i + 1, 13] = dt.Rows[j]["StockValue"];
                    j++;
                }
            }
            SW.SWRowHeaderNocomp(flxGrdRej);
            flxGrdRej.AutoSizeCols();
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                flxGrdRej.Rows.Count = 1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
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

        private void FrmStockStatement_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Stock Statement");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(flxGrdRej);
                flxGrdRej.Rows.Count = 1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                flxGrdRej.Rows.Count = 1;
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
                BtnProcess.Visible = true;
                BtnRefresh.Visible = true;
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
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(String Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("FGStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("SCStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("RejToSupStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("WIPStock", typeof(string)));            
            DtData.Columns.Add(new DataColumn("ScrapStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReworkStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("ClosingStock", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockValue", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(string)));

            for (int i = 0; i < flxGrdRej.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                if (Convert.ToString(flxGrdRej[i + 1, 1]) != "")
                {
                    DRow["EntryNo"] = Convert.ToString(com);
                    DRow["ItemCode"] = Convert.ToString(flxGrdRej[i + 1, 1]);
                    DRow["ItemName"] = Convert.ToString(flxGrdRej[i + 1, 2]);
                    DRow["Uom"] = Convert.ToString(flxGrdRej[i + 1, 3]);
                    DRow["ItemStock"] = Convert.ToString(flxGrdRej[i + 1, 4]);
                    DRow["FGStock"] = Convert.ToString(flxGrdRej[i + 1, 5]);
                    DRow["SCStock"] = Convert.ToString(flxGrdRej[i + 1, 6]);
                    DRow["RejToSupStock"] = Convert.ToString(flxGrdRej[i + 1, 7]);
                    DRow["WIPStock"] = Convert.ToString(flxGrdRej[i + 1, 8]);
                    DRow["ScrapStock"] = Convert.ToString(flxGrdRej[i + 1, 9]);
                    DRow["ReworkStock"] = Convert.ToString(flxGrdRej[i + 1, 10]);
                    DRow["ClosingStock"] = Convert.ToString(flxGrdRej[i + 1, 11]);
                    DRow["Rate"] = Convert.ToString(flxGrdRej[i + 1, 12]);
                    DRow["StockValue"] = Convert.ToString(flxGrdRej[i + 1, 13]);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtInsert = BL.StockStatement(com.ToString(), TxtEntryDate.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtLocCode.Text, TxtFrom.Text, TxtTo.Text, 
            SWOT_MFG.MdlAuto.StrUserName, Type, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            //FillGrid();
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                flxGrdRej.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Stock Statement");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                CodeGen();
                BtnProcess.Visible = true;
                BtnRefresh.Visible = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FrmStockStatement_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockStatement_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Stock Statement");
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

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtEntryNo.Clear();
            TxtEntryDate.Clear();
            TxtAccYear.Clear();
            flxGrdRej.Rows.Count = 1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_StockStatementHd", "EntryNo", TxtLocCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                        return;
                    }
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
                    SW.SetFunctionalrights("Stores", "Stock Statement");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    flxGrdRej.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    CodeGen();
                    BtnProcess.Visible = true;
                    BtnRefresh.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbStockDetails_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbStockDetails.SelectedTab.Text == "View")
                {
                    flxGrdRej.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtSFromDate.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtSToDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtSToDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        flxGrdRej.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                        CodeGen();
                        BtnProcess.Visible = true;
                        BtnRefresh.Visible = true;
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

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.SStockStatement("FillGrid", "", "", "", "");
            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                GrdOperation.Refresh();
            }
             /*   for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DTFill.Rows[i]["EntryNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DTFill.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = DTFill.Rows[i]["LocationCode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DTFill.Rows[i]["FromDt"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[4].Value = Convert.ToDateTime(DTFill.Rows[i]["ToDt"]).ToString("dd/MM/yyyy");
                }*/
            
        }

        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.SStockStatement("Get", TxtSEntryNo.Text, TxtSFromDate.Text, TxtSToDate.Text, TxtSLocCode.Text);
            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                SW.SWRowHeaderNo(GrdOperation);
            }
             
              /*  for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DTFill.Rows[i]["EntryNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DTFill.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = DTFill.Rows[i]["LocationCode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DTFill.Rows[i]["FromDt"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[4].Value = Convert.ToDateTime(DTFill.Rows[i]["ToDt"]).ToString("dd/MM/yyyy");
                }*/
            
        }

        private void FillGrid2()
        {
            //GrdOperation.Rows.Clear();
            DataTable DTFill = new DataTable();
            DTFill = BL.SStockStatement("ShowAll", "", "", "", "");
            int row = DTFill.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DTFill;
                SW.SWRowHeaderNo(GrdOperation);
                 
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
             FillGrid2();
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SStockStatement("SelectHd", EntryNo, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                    TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                    {
                        TxtEntryDate.Text = "";
                    }
                    else
                    {
                        TxtEntryDate.Text = (Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[0]["FromDt"]) == "")
                    {
                        TxtFrom.Text = "";
                    }
                    else
                    {
                        TxtFrom.Text = (Convert.ToDateTime(dt.Rows[0]["FromDt"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[0]["ToDt"]) == "")
                    {
                        TxtTo.Text = "";
                    }
                    else
                    {
                        TxtTo.Text = (Convert.ToDateTime(dt.Rows[0]["ToDt"]).ToString("dd/MM/yyyy"));
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string EntryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SStockStatement("SelectDt", EntryNo, "", "", "");
                int row = dt.Rows.Count;
                flxGrdRej.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        flxGrdRej.Rows.Add();
                        flxGrdRej[i + 1, 0] = dt.Rows[i]["SlNo"].ToString();
                        flxGrdRej[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        flxGrdRej[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        flxGrdRej[i + 1, 3] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        flxGrdRej[i + 1, 4] = dt.Rows[i]["ItemStock"].ToString();
                        flxGrdRej[i + 1, 5] = dt.Rows[i]["FGStock"].ToString();
                        flxGrdRej[i + 1, 6] = dt.Rows[i]["SCStock"].ToString();
                        flxGrdRej[i + 1, 7] = dt.Rows[i]["RejToSupStock"].ToString();
                        flxGrdRej[i + 1, 8] = dt.Rows[i]["WIPStock"].ToString();
                        flxGrdRej[i + 1, 9] = dt.Rows[i]["ScrapStock"].ToString();
                        flxGrdRej[i + 1, 10] = dt.Rows[i]["ReworkStock"].ToString();
                        flxGrdRej[i + 1, 11] = dt.Rows[i]["ClosingStock"].ToString();
                        flxGrdRej[i + 1, 12] = dt.Rows[i]["Rate"].ToString();
                        flxGrdRej[i + 1, 13] = dt.Rows[i]["StockValue"].ToString();
                    }
                }
                flxGrdRej.AutoSizeCols();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Stores", "Stock Statement");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";  
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        TxtEntryNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        TbStockDetails.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = false;
                        BtnProcess.Visible = false;
                        BtnRefresh.Visible = false;
                        TbStockDetails.Focus();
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

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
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

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
                    FrmV.Show(this);
                    e.Handled = true;
                }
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
                Callsearch("SEntry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
                FrmV.Show(this);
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
                lblEdit.Visible = true;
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
                lblEdit.Visible = false;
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
                    Callsearch("SEntry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SEntry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockStatement");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSFromDate_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtSFromDate.Text != "")
                {
                    if (TxtSFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSFromDate.Text);
                        TxtSFromDate.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtSFromDate.Focus();
                    }
                    else
                    {
                        if (TxtSToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtSToDate.Text), Convert.ToDateTime(TxtSFromDate.Text), "To Date") == false)
                            {
                                TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtSToDate.Focus();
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

        private void TxtSFromDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtSFromDate.Text != "")
                {
                    if (TxtSFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSFromDate.Text);
                        TxtSFromDate.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtSFromDate.Focus();
                    }
                    else
                    {
                        if (TxtSToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtSToDate.Text), Convert.ToDateTime(TxtSFromDate.Text), "To Date") == false)
                            {
                                TxtSFromDate.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                                TxtSFromDate.Focus();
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

        private void TxtSFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSFromDate);
                        e.Handled = true;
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
                TxtSFromDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSFromDate.Text != "")
                {
                    if (TxtSToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtSToDate.Text), Convert.ToDateTime(TxtSFromDate.Text), "To Date") == false)
                        {
                            TxtSFromDate.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                            TxtSFromDate.Focus();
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

        private void TxtSToDate_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtSFromDate.Text != "")
                {
                    if (TxtSFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSFromDate.Text);
                        TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtSToDate.Focus();
                    }
                    else
                    {
                        if (TxtSToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtSToDate.Text), Convert.ToDateTime(TxtSFromDate.Text), "To Date") == false)
                            {
                                TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtSToDate.Focus();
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

        private void TxtSToDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtSToDate.Text != "")
                {
                    if (TxtSToDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtSToDate.Text);
                        TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtSToDate.Focus();
                    }
                    else
                    {
                        if (TxtSToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtSToDate.Text), Convert.ToDateTime(TxtSFromDate.Text), "To Date") == false)
                            {
                                TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtSToDate.Focus();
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

        private void TxtSToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtSToDate);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSToDate.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSToDate.Text != "")
                {
                    if (TxtSFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtSFromDate.Text), Convert.ToDateTime(TxtSToDate.Text), "From Date") == false)
                        {
                            TxtSToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtSToDate.Focus();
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

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void TxtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEntryDate);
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



            
      