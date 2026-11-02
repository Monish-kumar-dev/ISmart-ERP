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
    public partial class frmReason : Form
    {
        SWOTCommon SW = new SWOTCommon();    
        Blayer BL = new Blayer();
        String StrAction,  ErrorResult;
   
        public frmReason()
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

        private void frmReason_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                StrAction = "Save";
                SW.SetFunctionalrights("Quality", "Reason Master");
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtReasonCode.Focus();
                Codegen();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void Codegen()
        {
            DataSet dt = new DataSet();
            dt = BL.ReasonMasterDS("MaxIncNo","");

            if (Convert.ToInt32(dt.Tables[0].Rows[0]["IncNo"]) == 0)
            {
                int incno = Convert.ToInt32(dt.Tables[0].Rows[0]["IncNo"]);
                TxtReasonCode.Text = "RC001";//+ Convert.ToString(String.Format("{0:D2}",incno));
            }
            else
            {
                int incno = Convert.ToInt32(dt.Tables[0].Rows[0]["IncNo"]);
                TxtReasonCode.Text = "RC" + Convert.ToString(String.Format("{0:D3}", incno + 1));
            }
        }

        private void FillGrid()
        {
            GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.ReasonMasterDS("Fill", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ReasonCode"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ReasonName"].ToString();
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ReasonType"].ToString();
                }
            }
        }
                    
        private void frmReason_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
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
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
                else if (StrAction == "Delete")
                {
                    Type = "Delete";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DtInsert = BL.ReasonMaster(TxtReasonCode.Text, TxtReasonName.Text,SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,
                TxtReasonCode.Text.Substring(2),CmbType.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);         
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Quality", "Reason Master");
                SW.SWFormButtonStatus(this, StrAction);
                TxtReasonCode.ReadOnly = false;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid();
                SW.SWCntrlsClear(this);
                TxtReasonName.Focus();
                Codegen();
                CmbType.SelectedIndex = -1;

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Reason":
                        SW.SWComSearch("select distinct ReasonName from Tbl_Reason", "Reason", "ReasonName", "", this, "", "Reason Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        
                        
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
                    case "Reason":
                        TxtSReasoncode.Text = FrmView.listvar;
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
       
        private void frmReason_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SWCallSave(this, "EXIT");
                SW.SetFunctionalrights("Quality", "Reason Master");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_Reason", "ReasonCode", TxtReasonCode.Text))
                    {
                        StrAction = "Save";
                    }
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
                    StrAction = "Cancel";
                    SW.SetFunctionalrights("Quality", "Reason Master");
                    SW.SWFormButtonStatus(this, StrAction);
                    TxtReasonCode.ReadOnly = false;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtReasonName.Focus();
                    FillGrid();
                    Codegen();
                    CmbType.SelectedIndex = -1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSReasoncode.Clear();
                FillGrid();
                TxtSReasoncode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void TxtSReasoncode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Reason");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReasonMas");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReasoncode_Enter(object sender, EventArgs e)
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

        private void TxtSReasoncode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Reason");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReasonMas");
                        FrmV.Show(this);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReasoncode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Reason");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ReasonMas");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReasoncode_Leave(object sender, EventArgs e)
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

        private void TxtSReasoncode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSReasoncode.Text != "")
                {
                    GrdOperation.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.ReasonMasterDS("Select", FrmView.listvar);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ReasonCode"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ReasonName"].ToString();
                            GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ReasonType"].ToString();
                        }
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

        private void TxtReasonCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtReasonCode.Text != "" && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_Reason", "ReasonCode", TxtReasonCode.Text) == false)
                    {
                        TxtReasonCode.Text = "";
                        TxtReasonCode.Focus();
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

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, StrAction);
                        
                        TxtReasonCode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                        TxtReasonName.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);
                        CmbType.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[2].Value);
                        SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, "Update");
                        TxtReasonCode.ReadOnly = true;
                        TxtReasonName.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        StrAction = "Delete";


                        SW.SetFunctionalrights("Quality", "Reason Master");
                        SW.SWFormButtonStatus(this, StrAction);

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        
                        if (SW.ChkReverseData("This Reason", "Tbl_FinalInspRej", "ReasonCode", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "FinalInspection"))
                        {
                            if (SW.ChkReverseData("This Reason", "Tbl_InpInspRej", "ReasonCode", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "InprocessInspection"))
                            {
                                if (SW.ChkReverseData("This Reason", "TBL_SUPPINSPREADT", "REASONCODE", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "ReceivingInspection"))
                                {
                                    if (SW.ChkReverseData("This Reason", "SALESRETURNINSPREADT", "REASONCODE", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "SalesReturnInspection"))
                                    {
                                        if (SW.ChkReverseData("This Reason", "Tbl_SCInspRej", "ReasonCode", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "SubContractorInspection"))
                                        {
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                DeleteDtData = BL.DeleteReason("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                                if (StrDeleteErrorResult == "547")
                                                {
                                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                                }
                                                else if (StrDeleteErrorResult == "No Error")
                                                {
                                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                    SW.SWCntrlsClear(this);
                                                    FillGrid();
                                                    Codegen();
                                                }
                                                else
                                                {
                                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                        }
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

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReasonCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtReasonCode.Text != "" && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_Reason", "ReasonCode", TxtReasonCode.Text) == false)
                    {
                        TxtReasonCode.Text = "";
                        TxtReasonCode.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
