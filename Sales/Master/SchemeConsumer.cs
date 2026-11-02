using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;

using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmSchemeConsumer : Form
    {
        DataTable dt = new DataTable();
        Blayer BL = new Blayer();
        String StrErrorResult, StrAction;
        SWOTCommon SW = new SWOTCommon();
        int _intIncNo;
        public FrmSchemeConsumer()
        {
            InitializeComponent();
        }

        private void CodeGen()
        {
            if (StrAction == "Save" || StrAction == "Update")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_GenMatIssHd", "Inc_No","AccYear","", SWOT_MFG.MdlAuto.StrAccYear,"");
                TxtDocuNo.Text = "SCH" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
            }
            TxtDocDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = MdlAuto.StrAccYear;
        }

        private void InsertTable(string FlagType)
        {
            String SchType = "";
            if (FlagType == "Insert")
            {
                CodeGen();
            }

            if (ChkConType.Checked == true)
            {
                SchType = ChkConType.Text;
            }
            else if (ChkDealType.Checked == true)
            {
                SchType = ChkDealType.Text;

            }
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtDocuNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DocumentNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Descripion", typeof(string)));
            DtData.Columns.Add(new DataColumn("Model", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchModel", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purchase", typeof(string)));
            DtData.Columns.Add(new DataColumn("Free", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchPrice", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdSch.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["DocumentNo"] = Convert.ToString(com);
                DRow["ItemCode"] = Convert.ToString(GrdSch.Rows[i].Cells[0].Value);
                DRow["Descripion"] = Convert.ToString(GrdSch.Rows[i].Cells[1].Value);
                DRow["Model"] = Convert.ToString(GrdSch.Rows[i].Cells[2].Value);
                DRow["SchItemCode"] = Convert.ToString(GrdSch.Rows[i].Cells[3].Value);
                DRow["SchItemName"] = Convert.ToString(GrdSch.Rows[i].Cells[4].Value);
                DRow["SchModel"] = Convert.ToString(GrdSch.Rows[i].Cells[5].Value);
                DRow["Purchase"] = Convert.ToString(GrdSch.Rows[i].Cells[6].Value);
                DRow["Free"] = Convert.ToString(GrdSch.Rows[i].Cells[7].Value);
                DRow["SchPrice"] = Convert.ToString(GrdSch.Rows[i].Cells[8].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            dt = BL.Scheme(com.ToString(), TxtDocDate.Text, SchType, TxtSchDes.Text, TxtEffFrom.Text, TxtEffecTo.Text, CmbState1.Text, TxtExtTo.Text, _intIncNo.ToString(),
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtAccYear.Text,
            SWOT_MFG.MdlAuto.StrUserName,
            FlagType, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
               // MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                MessageBox.Show("Scheme No" + " " + TxtDocuNo.Text + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
             
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Warehouse", "Scheme");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdSch.Rows.Clear();
                CodeGen();
                FillGrid();
                ChkConType.Checked = false;
                ChkDealType.Checked = false;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

   
        private void FillGrid()
        {
            GrdSchEdit.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectScheme("Fill", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSchEdit.Rows.Add();
                    GrdSchEdit.Rows[i].Cells[0].Value = dt.Rows[i]["DocumentNo"].ToString();
                    GrdSchEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DocumentDate"]).ToString("dd/MM/yyyy");
                    GrdSchEdit.Rows[i].Cells[2].Value = dt.Rows[i]["SchemeDescription"].ToString();

                }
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

        public void DisplayHeaderTable(String Type, String DocNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectScheme("SelectHd", DocNo);
            if (dt.Rows.Count > 0)
            {
                TxtSchDes.Text = dt.Rows[0]["SchemeDescription"].ToString();
                TxtEffFrom.Text = Convert.ToDateTime(dt.Rows[0]["EffectiveFrom"]).ToString("dd/MM/yyyy");
                TxtEffecTo.Text = Convert.ToDateTime(dt.Rows[0]["EffectiveTo"]).ToString("dd/MM/yyyy");
                TxtExtTo.Text = Convert.ToDateTime(dt.Rows[0]["ExtendedTo"]).ToString("dd/MM/yyyy");
                CmbState1.Text = dt.Rows[0]["State"].ToString();
                if (dt.Rows[0]["SchemeType"].ToString() == "Consumer Type")
                {
                    ChkConType.Checked = true;
                }
                else
                {
                    ChkDealType.Checked = true;
                }
            }
        }

        public void DisplayDtTable(String Type, String DocNo)
        {
            GrdSch.Rows.Clear();
            //  string DocNo = Convert.ToString(GrdSchEdit.CurrentRow.Cells[0].Value);
            dt = BL.SelectScheme("SelectDt", DocNo);
            if (dt.Rows.Count > 0)
            {
                GrdSch.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSch.Rows.Add();
                    GrdSch.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                    GrdSch.Rows[i].Cells[1].Value = dt.Rows[i]["Descripion"].ToString();
                    GrdSch.Rows[i].Cells[2].Value = dt.Rows[i]["Model"].ToString();
                    GrdSch.Rows[i].Cells[3].Value = dt.Rows[i]["SchItemCode"].ToString();
                    GrdSch.Rows[i].Cells[4].Value = dt.Rows[i]["SchItemName"].ToString();
                    GrdSch.Rows[i].Cells[5].Value = dt.Rows[i]["SchModel"].ToString();
                    GrdSch.Rows[i].Cells[6].Value = dt.Rows[i]["Purchase"].ToString();
                    GrdSch.Rows[i].Cells[7].Value = dt.Rows[i]["Free"].ToString();
                    GrdSch.Rows[i].Cells[8].Value = dt.Rows[i]["SchPrice"].ToString();
                }
            }
        }

        private void GrdSchEdit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSchEdit.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSchEdit.CurrentCell.ColumnIndex == 3)
                    {
                        //FrmSchemeConsumer_Activated("", e);
                        SW.SetFunctionalrights("HR", "Scheme");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        String sp = Convert.ToString(GrdSchEdit.CurrentRow.Cells[0].Value);
                        string[] sps = sp.Split("/".ToCharArray());
                        TxtDocuNo.Text = sps[0];
                        TxtDocDate.Text = Convert.ToDateTime(GrdSchEdit.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdSchEdit.CurrentRow.Cells[0].Value));
                        DisplayDtTable("SelectDt", Convert.ToString(GrdSchEdit.CurrentRow.Cells[0].Value));
                        tabControl1.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSchEdit.CurrentCell.ColumnIndex == 4)
                    {
                        //FrmSchemeConsumer_Activated("", e);
                        SW.SetFunctionalrights("Warehouse", "Scheme");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectScheme("Delete", Convert.ToString(GrdSchEdit.CurrentRow.Cells[0].Value));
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

        private void GrdSch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSch);
        }

        private void GrdSch_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSch);
        }

        private void GrdSchEdit_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchEdit);
        }

        private void GrdSchEdit_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdSchEdit);
        }

        private void FrmSchemeConsumer_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdSchEdit);
                SW.SWRowHeaderNo(GrdSchEdit);
                SW.SWGridColor(GrdSch);
                SW.SWRowHeaderNo(GrdSch);
                SW.SetFunctionalrights("Warehouse", "Scheme");
                StrAction = "Save";
                CodeGen();
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                GrdSch.Columns[8].Visible = false;

              }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSchemeConsumer_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSchemeConsumer_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Warehouse", "Scheme");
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

      
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
           
        }

        private void DtpEffFrm_ValueChanged(object sender, EventArgs e)
        {
            TxtEffFrom.Text = Convert.ToDateTime(DtpEffFrm.Text).ToString("dd/MM/yyyy");

            try
            {
                if (TxtEffFrom.Text != "")
                {
                    if (TxtEffFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtEffFrom.Text);
                        TxtEffFrom.Clear();
                        TxtEffFrom.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Effective From Date", Convert.ToDateTime(TxtDocDate.Text), Convert.ToDateTime(TxtEffFrom.Text), "Documnet Date") == false)
                        {
                            TxtEffFrom.Text = "";
                            TxtEffFrom.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void DtpEffTo_ValueChanged(object sender, EventArgs e)
        {
            TxtEffecTo.Text = Convert.ToDateTime(DtpEffTo.Text).ToString("dd/MM/yyyy");


            try
            {
                if (TxtEffecTo.Text != "")
                {
                    if (TxtEffecTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtEffecTo.Text);
                        TxtEffecTo.Clear();
                        TxtEffecTo.Focus();
                    }
                    else if (TxtEffecTo.Text != "")
                    {
                        if (SW.EntryDtChkLess("Effective To Date", Convert.ToDateTime(TxtEffFrom.Text), Convert.ToDateTime(TxtEffecTo.Text), "Effective From Date") == false)
                        {
                            TxtEffecTo.Text = "";
                            TxtEffecTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DtpExtTo_ValueChanged(object sender, EventArgs e)
        {
            TxtExtTo.Text = Convert.ToDateTime(DtpExtTo.Text).ToString("dd/MM/yyyy");


            try
            {
                if (TxtExtTo.Text != "")
                {
                    if (TxtExtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtExtTo.Text);
                        TxtExtTo.Clear();
                        TxtExtTo.Focus();
                    }
                    else if (TxtExtTo.Text != "")
                    {
                        if (SW.EntryDtChkLess("Extend Date", Convert.ToDateTime(TxtExtTo.Text), Convert.ToDateTime(TxtExtTo.Text), "Effective To Date") == true)
                        {
                            TxtExtTo.Text = "";
                            TxtExtTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DtpDoc_ValueChanged(object sender, EventArgs e)
        {
            TxtDocDate.Text = Convert.ToDateTime(DtpDoc.Text).ToString("dd/MM/yyyy");
        }

        private void TxtDocuNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtDocuNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "DocNoEdit":
                    SW.SWComSearch("select distinct DocumentNo,DocumentDate,SchemeDescription from Tbl_SchemeHd", "DocNoEdit", "DocumentNo", "DocumentDate", this, "", "Document Code", "Document No", "Asc", "SchemeDescription", "SchemeDescription", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Item":
                    SW.SWComSearch("select distinct ItemCode,ItemName,Model from Tbl_ItemHd Where MainGroup in ('Fg')", "Item", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Asc", "Model", "Model", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "SchItem":
                    SW.SWComSearch("select distinct ItemCode,ItemName,Model from Tbl_ItemHd Where MainGroup in ('Fg')", "SchItem", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Asc", "Model", "Model", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "DocNoEdit":
                    TxtSDocNo.Text = FrmView.listvar;
                    break;

                case "Item":
                    int RowCount = GrdSch.RowCount;
                    if ((GrdSch.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdSch, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            RowCount = GrdSch.RowCount;
                            GrdSch.Rows.Add();
                            GrdSch.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdSch.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdSch.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdSch.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdSch.CurrentCell = GrdSch.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("This Item Code is Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReaptedTwo(GrdSch, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            RowCount = GrdSch.RowCount;
                            GrdSch.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdSch.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdSch.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdSch.CurrentRow.Cells[3].Selected = true;
                            GrdSch.CurrentCell = GrdSch.CurrentRow.Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("This Item Code is Already Exist", SW.strCompanyName);
                        }
                    }
                    break;

                case "SchItem":
                        GrdSch.CurrentRow.Cells[3].Value = FrmView.listvar;
                        GrdSch.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                        GrdSch.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                        GrdSch.CurrentRow.Cells[6].Selected = true;
                        GrdSch.CurrentCell = GrdSch.CurrentRow.Cells[6];
                        break;
            }
        }

        private void TxtSDocNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DocNoEdit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDocNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblF1Edit.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDocNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblF1Edit.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDocNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DocNoEdit");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDocNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DocNoEdit");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                    FrmV.Show(this);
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

        private void TxtSDocNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDocNo.Text != "")
                {
                    GrdSchEdit.Rows.Clear();
                    DataTable dt = new DataTable();
                    dt = BL.SelectScheme("TxtChanged", TxtSDocNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdSchEdit.Rows.Add();
                            GrdSchEdit.Rows[i].Cells[0].Value = dt.Rows[i]["DocumentNo"].ToString();
                            GrdSchEdit.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["DocumentDate"]).ToString("dd/MM/yyyy");
                            GrdSchEdit.Rows[i].Cells[2].Value = dt.Rows[i]["SchemeDescription"].ToString();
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

        private void GrdSch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdSch.CurrentCell.ColumnIndex == 0)
                {
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                        FrmV.Show(this);
                    }
                }
                if (GrdSch.CurrentCell.ColumnIndex == 3)
                {
                    {
                        Callsearch("SchItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                        FrmV.Show(this);
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSch, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdSch.CurrentCell.ColumnIndex == 0)
                    {
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                            FrmV.Show(this);
                        }
                    }
                    if (GrdSch.CurrentCell.ColumnIndex == 3)
                    {
                        {
                            Callsearch("SchItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSch);
                }

                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSch.Rows.Insert(GrdSch.CurrentRow.Index, DataGrid);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdSch.CurrentCell.ColumnIndex == 0)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                        FrmV.Show(this);
                    }
                    if (GrdSch.CurrentCell.ColumnIndex == 3)
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            Callsearch("SchItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Scheme");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDocDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDocDate);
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

        private void TxtEffFrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEffFrom);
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

        private void TxtEffecTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtEffecTo);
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

        private void TxtExtTo_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtExtTo);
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

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        CodeGen();
                    }
                }
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    ChkConType.Checked = false;
                    ChkDealType.Checked = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        CodeGen();
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        ChkConType.Checked = false;
                        ChkDealType.Checked = false;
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

        private void FrmSchemeConsumer_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Distributor", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Distributor", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void TxtDocDate_Enter(object sender, EventArgs e)
        {
            lbldate.Visible = true;
        }

        private void TxtDocDate_Leave(object sender, EventArgs e)
        {
            lbldate.Visible = false;
        }

        private void CmbState1_Enter(object sender, EventArgs e)
        {
           //CmbState1.Items.Clear();
           // DataTable dt1 = new DataTable();
           // dt1 = BL.SelectScheme("State", "");

           // for (int i = 0; i <= dt1.Rows.Count; i++)
           // {
           //     CmbState1.Items.Add(dt1);
           // }
        }

        private void CmbState1_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void CmbState1_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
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
                        GrdSch.Columns[8].Visible = false;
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
                    SW.SetFunctionalrights("Warehouse", "Scheme");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdSch.Rows.Clear();
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CodeGen();
                    if (ChkConType.Checked == true)
                    {
                        ChkConType.Checked = false;
                    }
                    if (ChkDealType.Checked == true)
                    {
                        ChkDealType.Checked = false;
                    }
                    GrdSch.Columns[8].Visible = false;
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

        private void ChkConType_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkConType.Checked == true)
            {
                ChkDealType.Checked = false;
                GrdSch.Columns[8].Visible = true;
            }
        }

        private void ChkDealType_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkDealType.Checked == true)
            {
                ChkConType.Checked = false;
                GrdSch.Columns[8].Visible = false;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
                TxtSDocNo.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffecTo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtEffecTo.Text != "")
                {
                    if (TxtEffecTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtEffecTo.Text);
                        TxtEffecTo.Clear();
                        TxtEffecTo.Focus();
                    }
                    else if (TxtEffecTo.Text != "")
                    {
                        if (SW.EntryDtChkLess("Effective To Date", Convert.ToDateTime(TxtEffFrom.Text), Convert.ToDateTime(TxtEffecTo.Text), "Effective From Date") == false)
                        {
                            TxtEffecTo.Text = "";
                            TxtEffecTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtExtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtExtTo.Text != "")
                {
                    if (TxtExtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtExtTo.Text);
                        TxtExtTo.Clear();
                        TxtExtTo.Focus();
                    }
                    else if (TxtExtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Extend Date", Convert.ToDateTime(TxtExtTo.Text), Convert.ToDateTime(TxtExtTo.Text), "Effective To Date") == false)
                        {
                            TxtExtTo.Text = "";
                            TxtExtTo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                 if (TxtEffFrom.Text != "")
                {
                    if (TxtEffFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtEffFrom.Text);
                        TxtEffFrom.Clear();
                        TxtEffFrom.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkLess("Effective From Date", Convert.ToDateTime(TxtDocDate.Text), Convert.ToDateTime(TxtEffFrom.Text), "Documnet Date") == false)
                        {
                            TxtEffFrom.Text = "";
                            TxtEffFrom.Focus();
                        }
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
