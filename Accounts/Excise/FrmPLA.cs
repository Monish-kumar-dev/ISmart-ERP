using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Drawing.Drawing2D;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmPLA : Form
    {
        String AccYear = MdlAuto.StrAccYear;
        SWOTCommon SW = new SWOTCommon();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmPLA()
        {
            InitializeComponent();
        }
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private int WM_QUERYENDSESSION = 0x11;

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
            else if (m.Msg.Equals(WM_QUERYENDSESSION))
            {
                con = SW.SwotConnection();
                con.Open();
                cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            base.WndProc(ref m);
        }

        public void RowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 6; y++)
                {
                    GV[y + 6, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  LocationCode,LocationName  from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "InvNo":
                        
                            SW.SWComSearch(" Select DISTINCT InvoiceNo,InvoiceDate from Tbl_InvoiceHd where LocationCode='" + TxtLocCode.Text + "' and  AccYear='" + MdlAuto.StrAccYear + "'", "InvNo", "InvoiceNo", "InvoiceDate", this, "", "Invoice No", "Invoice Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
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
                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "InvNo":
                        TxtInvNo.Text = FrmView.listvar;

                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

       
        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocCode.Text != "" && TxtInvNo.Text == "")
            {


                dt = BL.SelectPLARpt(TxtLocCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, "Location", "");
                if (dt.Rows.Count > 0)
                {
                    //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPla.Rows.Count = 6;
                    GrdPla.Rows.Fixed = 6;
                    GrdPla.Cols.Count = 15;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdPla.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPla.AllowDragging = AllowDraggingEnum.Both;
                    GrdPla.AllowFreezing = AllowFreezingEnum.Both;

                    for (int i = 0; i < GrdPla.Cols.Count; i++)
                        GrdPla[0, i] = "ISMART  " + SW.AccountYear().ToString();
                    for (int i = 0; i < GrdPla.Cols.Count; i++)
                        GrdPla[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd / MMM / yyyy");
                    for (int i = 0; i < GrdPla.Cols.Count; i++)
                        GrdPla[2, i] = "PERSONAL LEDGER ACCOUNT. " + SW.AccountYear().ToString();

                    GrdPla[3, 0] = "SLNo.";
                    GrdPla[3, 1] = "Invoice Date";
                    GrdPla[3, 2] = "Invoice Type";
                    GrdPla[3, 3] = "Invoice No";
                    GrdPla[3, 4] = "Tariff No";
                    
                    GrdPla[4, 1] = "Invoice Date";
                    GrdPla[4, 2] = "Invoice Type";
                    GrdPla[4, 3] = "Invoice No";
                    GrdPla[4, 4] = "Tariff No";
                    GrdPla[3, 5] = "BASIC EXCISE DUTY";
                    GrdPla[3, 6] = "BASIC EXCISE DUTY";
                    GrdPla[3, 7] = "BASIC EXCISE DUTY";
                    GrdPla[3, 8] = "EDUCATIONAL CESS";
                    GrdPla[3, 9] = "EDUCATIONAL CESS";
                    GrdPla[3, 10] = "EDUCATIONAL CESS";
                    GrdPla[3, 11] = "HIGHER EDUCATIONAL CESS";
                    GrdPla[3, 12] = "HIGHER EDUCATIONAL CESS";
                    GrdPla[3, 13] = "HIGHER EDUCATIONAL CESS";

                    GrdPla[4, 5] = "Credit";
                    GrdPla[4, 6] = "Debit";
                    GrdPla[4, 7] = "Balance";

                    GrdPla[4, 8] = "Credit";
                    GrdPla[4, 9] = "Debit";
                    GrdPla[4, 10] = "Balance";

                    GrdPla[4, 11] = "Credit";
                    GrdPla[4, 12] = "Debit";
                    GrdPla[4, 13] = "Balance";


                    GrdPla.Cols[0].Width = 50;
                    GrdPla.Cols[1].Width = 100;
                    GrdPla.Cols[2].Width = 150;
                    GrdPla.Cols[3].Width = 200;
                    GrdPla.Cols[4].Width = 150;
                    GrdPla.Cols[5].Width = 100;
                    GrdPla.Cols[6].Width = 100;
                    GrdPla.Cols[7].Width = 100;
                    GrdPla.Cols[8].Width = 100;
                    GrdPla.Cols[9].Width = 100;
                    GrdPla.Cols[10].Width = 100;
                    GrdPla.Cols[11].Width = 100;
                    GrdPla.Cols[12].Width = 100;
                    GrdPla.Cols[13].Width = 100;

                    GrdPla.Rows[0].AllowMerging = true;
                    GrdPla.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdPla.Rows[1].AllowMerging = true;
                    GrdPla.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    GrdPla.Rows[2].AllowMerging = true;
                    GrdPla.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                    //GrdPla.Cols[0].AllowMerging = true;
                    GrdPla.Cols[1].AllowMerging = true;
                    GrdPla.Cols[2].AllowMerging = true;
                    GrdPla.Cols[3].AllowMerging = true;
                    GrdPla.Cols[4].AllowMerging = true;
                    GrdPla.Cols[5].AllowMerging = true;

                    GrdPla.ExtendLastCol = true;

                    GrdPla.Tree.Style = TreeStyleFlags.Simple;
                    GrdPla.Tree.Column = 0;


                    for (int i = 0; i < dt.Rows.Count; i++)
                    {

                        GrdPla.Rows.Add();
                        GrdPla[GrdPla.Rows.Count - 1, 1] = Convert.ToDateTime(dt.Rows[i]["InvoiceDate"]).ToString("dd/MM/yyyy");
                        GrdPla[GrdPla.Rows.Count - 1, 2] = dt.Rows[i]["InvoiceType"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 3] = dt.Rows[i]["InvoiceNo"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 4] = dt.Rows[i]["TariffNo"].ToString();
                        //GrdPla[GrdPla.Rows.Count - 1, 5] = dt.Rows[i]["EXTaxPer"].ToString();
                        //GrdPla[GrdPla.Rows.Count - 1, 6] = dt.Rows[i]["EXTaxPer"].ToString();
                        //GrdPla[GrdPla.Rows.Count - 1, 7] = dt.Rows[i]["EXTaxPer"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 8] = dt.Rows[i]["EDAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 9] = dt.Rows[i]["EDAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 10] = dt.Rows[i]["EDAmt"].ToString();
                        //GrdPla[GrdPla.Rows.Count - 1, 11] = dt.Rows[i]["SHAmt"].ToString();
                        //GrdPla[GrdPla.Rows.Count - 1, 12] = dt.Rows[i]["SHAmt"].ToString();
                        //GrdPla[GrdPla.Rows.Count - 1, 13] = dt.Rows[i]["SHAmt"].ToString();
                    }

                    RowHeaderNoComp1(GrdPla);
                }
            }

            if (TxtLocCode.Text != "" && TxtInvNo.Text != "")
            {
                DataTable dtinv = new DataTable();
                dtinv = BL.SelectPLARpt(TxtLocCode.Text, (TxtFrom.Text), (TxtTo.Text), TxtAccountYear.Text, "InvNo", TxtInvNo.Text);
                if (dtinv.Rows.Count > 0)
                {
                    //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                    GrdPla.Rows.Count = 2;
                    GrdPla.Rows.Fixed = 2;
                    GrdPla.Cols.Count = 14;
                    // allow merging (that's the whole point)

                    //set merging, dragging and freezing permissions
                    GrdPla.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPla.AllowDragging = AllowDraggingEnum.Both;
                    GrdPla.AllowFreezing = AllowFreezingEnum.Both;


                    GrdPla[0, 0] = "SLNo";
                    GrdPla[0, 1] = "Invoice Date";
                    GrdPla[0, 2] = "Invoice Type";
                    GrdPla[0, 3] = "Invoice No";
                    GrdPla[0, 4] = "Tariff No";
                    GrdPla[0, 5] = "BASIC EXCISE DUTY";
                    GrdPla[0, 6] = "BASIC EXCISE DUTY";
                    GrdPla[0, 7] = "BASIC EXCISE DUTY";
                    GrdPla[0, 8] = "EDUCATIONAL CESS";
                    GrdPla[0, 9] = "EDUCATIONAL CESS";
                    GrdPla[0, 10] = "EDUCATIONAL CESS";
                    GrdPla[0, 11] = "HIGHER EDUCATIONAL CESS";
                    GrdPla[0, 12] = "HIGHER EDUCATIONAL CESS";
                    GrdPla[0, 13] = "HIGHER EDUCATIONAL CESS";

                    GrdPla[1, 5] = "Credit";
                    GrdPla[1, 6] = "Debit";
                    GrdPla[1, 7] = "Balance";

                    GrdPla[1, 8] = "Credit";
                    GrdPla[1, 9] = "Debit";
                    GrdPla[1, 10] = "Balance";

                    GrdPla[1, 11] = "Credit";
                    GrdPla[1, 12] = "Debit";
                    GrdPla[1, 13] = "Balance";
                    //DataTable dtFill = new DataTable();
                    //dtFill.Rows.Clear();

                    GrdPla.Cols[0].Width = 50;
                    GrdPla.Cols[1].Width = 100;
                    GrdPla.Cols[2].Width = 150;
                    GrdPla.Cols[3].Width = 200;
                    GrdPla.Cols[4].Width = 150;
                    GrdPla.Cols[5].Width = 100;
                    GrdPla.Cols[6].Width = 100;
                    GrdPla.Cols[7].Width = 100;
                    GrdPla.Cols[8].Width = 100;
                    GrdPla.Cols[9].Width = 100;
                    GrdPla.Cols[10].Width = 100;
                    GrdPla.Cols[11].Width = 100;
                    GrdPla.Cols[12].Width = 100;
                    GrdPla.Cols[13].Width = 100;


                    for (int i = 0; i < dtinv.Rows.Count; i++)
                    {

                        GrdPla.Rows.Add();
                        GrdPla[GrdPla.Rows.Count - 1, 1] = dtinv.Rows[i]["InvoiceDate"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 2] = dtinv.Rows[i]["InvoiceType"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 3] = dtinv.Rows[i]["InvoiceNo"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 4] = dtinv.Rows[i]["TariffNo"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 5] = dtinv.Rows[i]["EXTaxPer"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 6] = dtinv.Rows[i]["EXTaxPer"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 7] = dtinv.Rows[i]["EXTaxPer"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 8] = dtinv.Rows[i]["EDAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 9] = dtinv.Rows[i]["EDAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 10] = dtinv.Rows[i]["EDAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 11] = dtinv.Rows[i]["SHAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 12] = dtinv.Rows[i]["SHAmt"].ToString();
                        GrdPla[GrdPla.Rows.Count - 1, 13] = dtinv.Rows[i]["SHAmt"].ToString();
                    }

                    RowHeaderNoComp1(GrdPla);
                }
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            GrdPla.Rows.Count = 2;
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtInvNo.Clear();
            
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PLA");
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

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PLA");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PLA");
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

        private void TxtInvNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InvNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PLA");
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

        private void TxtInvNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InvNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PLA");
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

        private void TxtInvNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InvNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PLA");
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

        private void FrmPLA_Load(object sender, EventArgs e)
        {
            TxtAccountYear.Text = SW.AccountYear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

            }
        }

        private void FrmPLA_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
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
                TxtTo.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPla.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
       
    }
}
