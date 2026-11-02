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
    public partial class FrmMainType : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int IncNo=0;
        private string MaintenCategory = "";
        

        public FrmMainType()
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
            dt = BL.SelectMainType("Show", "", "", "");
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
                case "MainType":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MAINTYPEMASTER", "MainType", "", "", "", "", "", "", "", "","");
                    break;
                case "Item":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "ITEMMASTER1","Item", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

    

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MainType":
                    MaintenCategory = FrmViewNew.listvar;
                    TxtSMainCode.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                    break;
                case "Item":
                    int CurRow = GrdflxEqualItem.RowSel;
                    //if (SW.SWFlexGridCheckReapted(GrdflxEqualItem, FrmViewNew.ListSubVar1, 1))
                    if (SW.SWFlexGridCheckReapted(GrdflxEqualItem, FrmViewNew.ListSubVar, 1))
                    {
                        GrdflxEqualItem[CurRow, 1] = FrmViewNew.listvar ;
                        GrdflxEqualItem[CurRow, 2] = FrmViewNew.ListSubVar;
                        GrdflxEqualItem[CurRow, 3] = FrmViewNew.ListSubVar1;
                        GrdflxEqualItem[CurRow, 4] = FrmViewNew.ListSubVar2;
                    }
                    else
                    {
                        MessageBox.Show("This ItemCode Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(GrdflxEqualItem);
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertMaintenType(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertMaintenType(StrFlagtype);
            }
        }
        private void AutoMainCode()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_MainType", "IncNo", "","","","");              
                TxtMainCode.Text = "MT" + Convert.ToString(string.Format("{0:D3}", IncNo));                
            }  
        }
        private void InsertMaintenType(String FlagType)
        {
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MainCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaintainType", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            if (StrAction == "Save")
            {                
                if (SW.ChkRepeatData("Tbl_MainType", "MainName", TxtMainName.Text) == false)
                {
                    TxtMainName.Text = "";
                    return;
                }
                
            }
            else if (StrAction == "Update")
            {
                IncNo = Convert.ToInt32(TxtMainCode.Text.Substring(2,3));
            }
            
            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < GrdflxEqualItem.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["MainCode"] = TxtMainCode.Text;
                DRow["MainItemCode"] = Convert.ToString(GrdflxEqualItem[i, 1]);
                DRow["ItemCode"] = Convert.ToString(GrdflxEqualItem[i, 2]);
                DRow["ItemName"] = Convert.ToString(GrdflxEqualItem[i, 3]);
                DRow["MaintainType"] = Convert.ToString(GrdflxEqualItem[i, 4]);
                DRow["SINo"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt.Rows.Clear();            

            dt = BL.InsertMainType(TxtMainCode.Text,TxtMainName.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),Convert.ToString(IncNo),DtAllocate,FlagType);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                AutoMainCode();
                GrdflxEqualItem.Rows.Count = 1;
                GrdflxEqualItem.Rows.Count = 2;
                GrdMainType.Rows.Count = 1;
                SW.SetFunctionalrights("Maintenance", "Maintenance Category");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Show");
                TxtMainName.Focus();
            }
            else if (StrErrorResult.Contains("Violation of PRIMARY KEY constraint PK_Tbl_Main_DOBC837B7C2624A9"))
            {
                MessageBox.Show("Maintenance Code Already Exist",SW.strCompanyName);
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
                    
                        if (SW.ValidateForm(this))
                        {
                            //if (SW.SWFlxGridValidate(GrdflxEqualItem))
                            //{
                                //for (int i = 0; i < GrdflxEqualItem.Rows.Count; i++)
                                //{
                                //    if (SW.ChkReverseData("This Item Code", "Tbl_MainTypeDt", "ItemCode", Convert.ToString(GrdflxEqualItem[i, 1]), "", "", "Maintenance Category") == false)
                                //    {
                                //        return;
                                //    }
                                //}
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            //}

                        }                    
                }
                else
                {
                    StrAction = "Update";
                    //if (SW.ChkReverseData("This Maintenance Code", "Tbl_MacChkHd", "MainCode", TxtMainCode.Text, "", "", "CheckList Mapping") == false)
                    //{
                    //    return;
                    //}
                    //else
                    //{                        
                    //        if (SW.ValidateForm(this))
                            {
                                //if (SW.SWFlxGridValidate(GrdflxEqualItem))
                                //{
                                    //for (int i = 0; i < GrdflxEqualItem.Rows.Count; i++)
                                    //{
                                    //    if (SW.ChkReverseData("This Item Code", "Tbl_MainTypeDt", "ItemCode", Convert.ToString(GrdflxEqualItem[i, 1]), "", "", "Maintenance Category") == false)
                                    //    {
                                    //        return;
                                    //    }
                                    //}
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                //}                            
                        }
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Maintenance Category");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdflxEqualItem.Rows.Count = 1;
                    GrdflxEqualItem.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid("Show");                                        
                    TxtMainName.Enabled = true;
                    TxtMainName.Focus();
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
                TxtSMainCode.Clear();                
                FillGrid("Show");
                FillGrid("Fill");                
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
                dt = BL.SelectMainType("Show", "", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectMainType("Fill", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "SelectCheckCode")
            {
                dt = BL.SelectMainType("Main",TxtMainCode.Text, "", "");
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
                    GrdMainType[i + 1, 1] = dt.Rows[i]["MainCode"].ToString();
                    GrdMainType[i + 1, 2] = dt.Rows[i]["MainName"].ToString();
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
                        SW.SetFunctionalrights("Maintenance", "Maintenance Category");
                        //StrAction = "Update";
                        //SW.SWFormButtonStatus(this, "Update");
                        if (SW.ChkReverseData("This Maintenance Code", "Tbl_MacChkHd", "MainCode", Convert.ToString(GrdMainType[selectedRow, 1]), "", "", "CheckList Mapping") == false)
                        {
                            BtnSubmit.Enabled = false;
                        }
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtMainCode.ReadOnly = true;
                        TxtMainCode.Text = Convert.ToString(GrdMainType[selectedRow, 1]);
                        TxtMainName.Text = Convert.ToString(GrdMainType[selectedRow, 2]);
                        GrdflxEqualItem.Rows.Count = 1;
                        //DisplayHdTable(Convert.ToString(GrdMainType[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(GrdMainType[selectedRow, 1]));
                        TabMainCategory.SelectedTab = Add;
                        //SW.SWFormButtonStatus(this, "Update");                            
                    }
                    else if (GrdMainType.ColSel == 4)
                    {
                        SW.SetFunctionalrights("Maintenance", "Maintenance Category");
                        if (SW.ChkReverseData("This Maintenance Category Code", "Tbl_MacChkHd", "MainCode", Convert.ToString(GrdMainType[selectedRow, 1]), "", "", "CheckList Mapping"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String DMainCode = Convert.ToString(GrdMainType[selectedRow, 1]);
                                string Temp = SW.SWGet_Name("MainCode", "Tbl_MainType", "MainCode", DMainCode);
                                if (DMainCode == Temp)
                                {
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectMainType("Delete", Convert.ToString(GrdMainType[selectedRow, 1]), "", "");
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
                                    MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                    FillGrid("Show");
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                    FillGrid("Fill");
                                }
                            }

                        }

                    }
                }
            }

            GrdMainType.Col = 1;
        }
        //public void DisplayHdTable(string MainCode)
        //{
        //    DataTable ds = new DataTable();
        //    dt = BL.SelectMainType("SelectHd", MainCode, "", "");
        //    if (dt.Rows.Count > 0)
        //    {
        //        txtjobnature.Text = dt.Rows[0]["JobNature"].ToString();
               
        //    }

        //}
        public void DisplayDtTable(string MainCode)
        {
            DataTable ds = new DataTable();
            dt = BL.SelectMainType("SelectDt", MainCode, "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdflxEqualItem.Rows.Add();
                    GrdflxEqualItem[i + 1, 0] = dt.Rows[i]["SINo"].ToString();
                    GrdflxEqualItem[i + 1, 1] = dt.Rows[i]["MainItemCode"].ToString();
                    GrdflxEqualItem[i + 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    GrdflxEqualItem[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    GrdflxEqualItem[i + 1, 4] = dt.Rows[i]["MaintainType"].ToString();

                    
                }
            }

        }
        private void FrmMainType_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Maintenance", "Maintenance Category");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmMainType_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Maintenance Category");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
            AutoMainCode();
            FillGrid("Show");
            FillGrid("Fill");
            CmbPageSize.SelectedIndex = 0;
            TxtMainName.Focus();
            if (GrdMainType.Rows.Count > 1)
            {
                FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                FillGrid("Fill");
                TxtMainName.Focus();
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
                TxtMainName.Focus();
            }
            new FormBorderizer(this.Controls);
            TxtMainName.Focus();
        }

        private void FrmMainType_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void TxtMainCode_Validated(object sender, EventArgs e)
        {
            if (TxtMainCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_MainType", "MainCode", TxtMainCode.Text) == false)
                    {
                        TxtMainCode.Text = "";
                        TxtMainName.Focus();
                    }
                }
            }
        }

        private void TxtSMainCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MainType");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainType");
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
                    Callsearch("MainType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainType");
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
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainType");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSMainCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (MaintenCategory != "")
            {
                GrdMainType.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectMainType("Select", MaintenCategory, "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdMainType.Rows.Add();
                        GrdMainType[i + 1, 1] = dt.Rows[i]["MainCode"].ToString();
                        GrdMainType[i + 1, 2] = dt.Rows[i]["MainName"].ToString();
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

        private void GrdflxEqualItem_Enter(object sender, EventArgs e)
        {
            lblhelp1.Visible = true;
            lblRowIns.Visible = true;
            LblRowDel.Visible = false;  
        }

        private void GrdflxEqualItem_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
            lblRowIns.Visible = false;
            LblRowDel.Visible = false;            
        }

        private void GrdflxEqualItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            else if ((int)e.KeyCode == keyCode)
            {
                if (GrdflxEqualItem.ColSel == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainType");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
            }
            if (e.KeyCode == Keys.F2)
            {
                LblRowDel.Visible = true;
                SW.C1RowDelete(GrdflxEqualItem);
                SW.SWRowHeaderNocomp(GrdflxEqualItem);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdflxEqualItem);
                SW.SWRowHeaderNocomp(GrdflxEqualItem);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdflxEqualItem, GrdflxEqualItem.Cols.Count, 13);
            }
        }

        private void GrdflxEqualItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = GrdflxEqualItem.Row;
            if (GrdflxEqualItem.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainType");
                    FrmV.Show(this);
                }
            }
        }
       
        private void GrdflxEqualItem_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void GrdflxEqualItem_Click(object sender, EventArgs e)
        {

        }

        private void GrdflxEqualItem_MouseDoubleClick_1(object sender, MouseEventArgs e)
        {
            if (GrdflxEqualItem.ColSel == 1)
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainType");
                FrmV.ShowDialog(this);
            }
        }

        private void TabMainCategory_TabIndexChanged(object sender, EventArgs e)
        {
            if (TabMainCategory.SelectedTab.Text == "Edit")
            {               
                if (GrdflxEqualItem.Rows.Count > 1)
                {
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                }
                else
                {
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;

                }
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                TxtPageNo.Text = TotalPage.ToString();
                TxtPageNo.Text = "1";
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("");
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    GrdflxEqualItem.Rows.Count = 1;
                    GrdflxEqualItem.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";                    
                }
            }

        }

        private void TabMainCategory_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtMainName_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtMainName, e);
            SW.DotValidate(TxtMainName, e);
            SW.charValidate(TxtMainName, e);
        }

        private void TxtMainName_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtMainName,5, 35, "Maintenance Name");
        }

        private void lblRowIns_Click(object sender, EventArgs e)
        {

        }      

    }
}
