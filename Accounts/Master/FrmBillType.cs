using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmBillType : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        public FrmBillType()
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

        private void FrmBillType_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SetFunctionalrights("Accounts", "Bill Type");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoGenCode();
                TxtBillType.Focus();

                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectBillType("AutoCompName","");
                SW.SWSetAutoCompleteTextBox(TxtBillType, DtSelect);
                //*****//
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void AutoGenCode()
        {
            if (StrAction == "Save")
            {
                string str1;
                string TmpStr;
                con = SW.SwotConnection();
                con.Open();
                str1 = "select MAX(IncNo) INCNO from Tbl_BillType";
                cmd = new SqlCommand(str1, con);
                SqlDataReader dr = cmd.ExecuteReader();
                while (dr.Read())
                {
                    TmpStr = dr["IncNo"].ToString();
                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                    {
                        TmpInc = "001";
                        String OperationCode = "" + TmpInc;
                        TxtEntryno.Text = OperationCode.ToString();
                    }
                    else
                    {
                        TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                        String OperationCode = "" + TmpInc.ToString();
                        TxtEntryno.Text = OperationCode.ToString();
                    }
                }
                SW.SwotConnection().Close();
            }
        }

        private void TxtBillType_TextChanged(object sender, EventArgs e)
        {
            TxtBillType.Text = TxtBillType.Text.ToUpper();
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
                if (TxtEntryno.Text == "")
                {
                    MessageBox.Show("EntryNo should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryno.Focus();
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
        private void FillGrid()
        {
            GrdType.Rows.Count = 1;
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectBillType("FillGrid","");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Count += 1;
                    GrdType[GrdType.Rows.Count - 1, 1] = selectDtData.Rows[i]["EntryNo"].ToString();
                    GrdType[GrdType.Rows.Count - 1, 2] = selectDtData.Rows[i]["BillTypeName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdType);
        }

        private void InsertTable(String Type)
        {
            if (Type == "Insert")
            {
                AutoGenCode();
            }
            dt.Rows.Clear();

            dt = BL.BillType(TxtEntryno.Text,TxtBillType.Text,MdlAuto.StrAccYearNew,TmpInc,MdlAuto.StrUserName,"",MdlAuto.SystemIP,Type,CmbPurBillType.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                 SW.SetFunctionalrights("Accounts", "Bill Type");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                AutoGenCode();
                TxtBillType.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectBillType("AutoCompName", "");
                SW.SWSetAutoCompleteTextBox(TxtBillType, DtSelect);
                //*****//
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void TxtBillType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "BillType":
                    SW.SWComSearch(" Select distinct EntryNo,BillTypeName From Tbl_BillType ", "BillType", "EntryNo", "BillTypeName", this, "", "Bill No", "Bill Type", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "BillType":
                    TxtsEntryNo.Text = FrmView.listvar;
                    break;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                     SW.SetFunctionalrights("Accounts", "Bill Type");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    AutoGenCode();
                    TxtBillType.Focus();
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

        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int Selectedrow = GrdType.Row;
                if (GrdType.MouseRow > 0)
                {
                    if (Convert.ToString(GrdType[Selectedrow, 1]) != "")
                    {
                        if (GrdType.ColSel == 3)
                        {
                             SW.SetFunctionalrights("Accounts", "Bill Type");
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            TxtEntryno.Text = Convert.ToString(GrdType[Selectedrow, 1]);
                            TxtBillType.Text = Convert.ToString(GrdType[Selectedrow, 2]);
                            CmbPurBillType.Text = SW.SWGet_Name("PurchaseBillType", "Tbl_BillType", "EntryNo", Convert.ToString(GrdType[Selectedrow, 1]));
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdType.ColSel == 4)
                        {
                             SW.SetFunctionalrights("Accounts", "Bill Type");

                            if (SW.ChkReverseData("Bill Type", "Tbl_PurchaseBillHd", "NBillType", Convert.ToString(GrdType[Selectedrow, 2]), "", "", "Purchase Bill Entry") == false)
                            {
                                return;
                            }
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.BillType(Convert.ToString(GrdType[Selectedrow, 1]), "", "", "", "", "", "", "Delete","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                TxtsEntryNo.Clear();
                                SW.SWCntrlsClear(this);
                                FillGrid();
                                AutoGenCode();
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

        private void TxtsEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BillType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillType");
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

        private void TxtsEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BillType");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillType");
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

        private void TxtsEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BillType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillType");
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

        private void TxtsEntryNo_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtsEntryNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtsEntryNo_TextChanged(object sender, EventArgs e)
        {
            GrdType.Rows.Count = 1;
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectBillType("TextChanged", TxtsEntryNo.Text);
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Count += 1;
                    GrdType[GrdType.Rows.Count - 1, 1] = selectDtData.Rows[i]["EntryNo"].ToString();
                    GrdType[GrdType.Rows.Count - 1, 2] = selectDtData.Rows[i]["BillTypeName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdType);
        }
    }
}
