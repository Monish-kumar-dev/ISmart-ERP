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
    public partial class FrmMainReason : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction,ErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int IncNo=0;
        private string SReasonCode="";


        public FrmMainReason()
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

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectMainReason("Show", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
            else if (rowCount % PageSize == 0)
            {
                this.TotalPage += 1;
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "MainReason":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MainReasonMaster", "MainReason", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MainReason":
                    SReasonCode = FrmViewNew.listvar;
                    TxtSReasonCode.Text = SW.SWGet_Name("ReasonName", "Tbl_MainReason", "ReasonCode", SReasonCode);
                    break;
            }
        }

        public void Codegen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_MainReason", "IncNo", "ReasonCode", "", "", TxtReasonCode.Text);
            TxtReasonCode.Text = "RC" + Convert.ToString(string.Format("{0:D3}", IncNo));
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
        
        private void InsertTable(string Type)
        {            
            if (StrAction == "Save")
            {
                if (SW.ChkRepeatData("Tbl_MainReason", "ReasonName", TxtReasonName.Text) == false)
                {
                    TxtReasonCode.Text = "";
                    TxtReasonName.Text = "";
                    return;
                }
                Codegen();
            }
            else if (StrAction == "Update")
            {
                IncNo = Convert.ToInt32(TxtReasonCode.Text.Substring(2, 3));
            }
            DataTable DtInsert = new DataTable();
            DtInsert = BL.MainReasonMaster(TxtReasonCode.Text, TxtReasonName.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,
                TxtReasonCode.Text.Substring(2,3));

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
                SW.SWFormButtonStatus(this, StrAction);
                TxtReasonCode.ReadOnly = false;
                SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FillGrid("Show");
                SW.SWCntrlsClear(this);
                TxtReasonName.Focus();                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_MainReason", "ReasonCode", TxtReasonCode.Text))
                    {
                        StrAction = "Save";
                        if (SW.ValidateForm(this))
                        {
                            //Codegen();
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
                //else
                //{
                //    StrAction = "Update";
                //}

                else if (BtnSubmit.Text != "&Submit")
                {
                    //if (SW.ChkReverseData("This Reason Code", "Tbl_MacBrDownRequestHd", "NatureOfFault", TxtReasonCode.Text, "", "", "BreakDown Requisition") == false)
                    //{
                    //    return;
                    //}
                    //else
                    //{
                        if (SW.ValidateForm(this))
                        {
                            //Codegen();
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                   // }
                }


                //if (SW.ValidateForm(this))
                //{
                //    Codegen();
                //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //    {
                //        ChangeRecord(StrAction);
                //    }
                //}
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
                SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid("Show");                    
                    TxtReasonName.Enabled = true;
                    TxtReasonCode.Focus();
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
                TxtSReasonCode.Clear();
                FillGrid("Show");               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }          
        }

        private void FillGrid(string Event)
        {
            con = SW.SwotConnection();
            con.Open();
            GrdMainType.Rows.Count = 1;
            DataTable dt = new DataTable();

            if (Event == "Show")
            {
                dt = BL.SelectMainReason("Show", "", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectMainReason("Fill", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "SelectReasonCode")
            {
                dt = BL.SelectMainReason("Main", TxtReasonCode.Text, "", "");
            }

            FillData(dt);           
        }

        private void FillData(DataTable dt)
        {
            GrdMainType.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdMainType.Rows.Add();
                    GrdMainType[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GrdMainType[i + 1, 1] = dt.Rows[i]["ReasonCode"].ToString();
                    GrdMainType[i + 1, 2] = dt.Rows[i]["ReasonName"].ToString();
                }
            }
        }

        private void GrdMainType_MouseClick(object sender, MouseEventArgs e)
        {
            int selectedRow = GrdMainType.Row;
            if (GrdMainType.MouseRow > 0)
            {
                if (selectedRow >= 1)
                {
                    if (GrdMainType.ColSel == 3)
                    {
                        SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, "Update");
                        if (!SW.ChkReverseData("This Reason Code", "Tbl_MacBrDownRequestHd", "NatureOfFault", Convert.ToString(GrdMainType[selectedRow, 1]), "", "", "BreakDown Requisition"))
                        {
                            BtnSubmit.Enabled = false;
                        }
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtReasonCode.ReadOnly = true;
                        TxtReasonCode.Text = Convert.ToString(GrdMainType[selectedRow, 1]);
                        TxtReasonName.Text = Convert.ToString(GrdMainType[selectedRow, 2]);
                        GrdMainType.Col = 2;
                    }
                    else if (GrdMainType.ColSel == 4)
                    {

                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
                        if (SW.ChkReverseData("This Reason Code", "Tbl_MacBrDownRequestHd", "NatureOfFault", Convert.ToString(GrdMainType[selectedRow, 1]), "", "", "BreakDown Requisition"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String SReasonCode = Convert.ToString(GrdMainType[selectedRow, 1]);
                                //String DSchType = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]);
                                //string TempDummyNo = SW.SWGet_Name("DummyNo", "Tbl_MacChkHd", "DummyNo", DDummyNo);
                                //if (DDummyNo == TempDummyNo)
                                string TempReasonCode = SW.SWGet_Name("ReasonCode", "Tbl_MainReason", "ReasonCode", SReasonCode);
                                if (SReasonCode == TempReasonCode)
                                {
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectMainReason("Delete", Convert.ToString(GrdMainType[selectedRow, 1]), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");

                                        if (GrdMainType.Rows.Count > 1)
                                        {
                                            FillGrid("Show");
                                            CmbPageSize.SelectedIndex = 1;
                                            CmbPageSize.SelectedIndex = 0;
                                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = false;
                                            FillGrid("Fill");
                                        }
                                        else
                                        {
                                            FillGrid("Show");
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = true;
                                            BtnFirst.Visible = false;
                                            BtnLast.Visible = false;
                                            BtnPrevious.Visible = false;
                                            BtnNext.Visible = false;
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = true;
                                            FillGrid("Fill");
                                        }
                                    }

                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }

                                }
                                else
                                {
                                    FillGrid("Show");
                                    CmbPageSize.SelectedIndex = 1;
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                    FillGrid("Fill");
                                }
                                //Autocomplete();
                            }
                        }

                    }
                }
            }

            GrdMainType.Col = 1;
        }

        private void FrmMainType_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmMainType_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Maintenance Reason");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
            FillGrid("Show");
            FillGrid("Fill");
            CmbPageSize.SelectedIndex = 0;

            if (GrdMainType.Rows.Count > 1)
            {
                FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                FillGrid("Fill");
            }
            else
            {
                FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                FillGrid("Fill");
            }
            new FormBorderizer(this.Controls);
            TxtReasonName.Focus();
        }

        private void FrmMainType_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void TxtMainCode_Validated(object sender, EventArgs e)
        {
            if (TxtReasonCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_MainReason", "ReasonCode", TxtReasonCode.Text) == false)
                    {
                        TxtReasonCode.Text = "";

                        TxtReasonName.Focus();
                    }
                }
            }
        }

        private void TxtSMainCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MainReason");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainReason");
            FrmV.ShowDialog(this);
        }

        private void TxtSMainCode_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSMainCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;  
        }

        private void TxtSMainCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainReason");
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

        private void TxtSMainCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MainReason");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainReason");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSMainCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (SReasonCode != "")
            {
                GrdMainType.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectMainReason("Select", SReasonCode, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdMainType.Rows.Add();
                        GrdMainType[i + 1, 1] = dt.Rows[i]["ReasonCode"].ToString();
                        GrdMainType[i + 1, 2] = dt.Rows[i]["ReasonName"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdMainType);
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");           
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GrdMainType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdMainType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");
                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }

                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("Show");
            FillGrid("Fill");
            TxtPageNo_Validated("", e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdMainType.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("Fill");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                    TxtPageNo.Text = "1";
                }
            }
        }

        private void TxtMainCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtReasonName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtReasonName, e);
            SW.DotValidate(TxtReasonName, e);
            SW.charValidate(TxtReasonName, e);
            
        }

        private void TxtReasonName_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtReasonName, 7, 150, "Reason Name");
        }

    }
}
