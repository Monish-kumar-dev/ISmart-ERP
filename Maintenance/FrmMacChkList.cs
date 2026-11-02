using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Reflection;
using System.Resources;

namespace SWOT_MFG
{
    public partial class FrmMacChkList : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        int IncNo = 0;

        public FrmMacChkList()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtCheckCode.Focus();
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
        
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "MacCheck":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MACCHKLISTMASTER", "MacCheck", "", "", "", "", "", "", "", "", "");
                break;  
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                IncNo = SW.SWGetMaxCode("Tbl_Checklist", "IncNo", "", "", "", "");
                TxtCheckCode.Text = "CL" + Convert.ToString(string.Format("{0:D3}", IncNo));                
            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MacCheck":
                    TxtSCheckCode.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void FillGrid(string Event)
        {
            con = SW.SwotConnection();
            con.Open();
            FlxGrdMainChk.Rows.Count = 1;
            DataTable dt = new DataTable();
            
            if (Event == "Show")
            {
                dt = BL.SelectCheckMaster("", "Show", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectCheckMaster("", "Fill", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "SelectCheckCode")
            {
                dt = BL.SelectCheckMaster(TxtCheckCode.Text, "Main","","");
            }
            else if (Event == "Load")
            {
                dt = BL.SelectCheckMaster("", "Load", "", "");
            }

            FillData(dt);            
        }
        private void FillData(DataTable dt)
        {
            FlxGrdMainChk.Rows.Count = 1;          
            if (dt.Rows.Count > 0)
            {
                
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdMainChk.Rows.Add();
                    //FlxGrdMainChk[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    FlxGrdMainChk[i + 1, 1] = dt.Rows[i]["CheckCode"].ToString();
                    FlxGrdMainChk[i + 1, 2] = dt.Rows[i]["CheckPoints"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FlxGrdMainChk);
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectCheckMaster("", "Show", "", "");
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlxGrdMainChk.Rows.Count > 1)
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

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlxGrdMainChk.Rows.Count > 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlxGrdMainChk.Rows.Count > 1)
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

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");            
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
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

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                   
                    Save();
                }
                else
                {
                    StrAction = "Update";                    
                    Save();
                }
        }

        public void Save()
        {
            if (SW.ValidateForm(this))
            {
                
                if (BtnSubmit.Text != "&Submit")
                {
                    //if (SW.ChkReverseData("This CheckCode", "Tbl_MacChkDt", "CheckCode", TxtCheckCode.Text, "", "", "CheckList Mapping") == false)
                    //{
                    //    return;
                    //}
                    //else
                   // {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                   // }

                }
                else
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
                
                //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                //    ChangeRecord(StrAction);
                //}
                
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertMacChkList(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertMacChkList(StrFlagtype);
            }
        }

        private void InsertMacChkList(String Type)
        {
            dt.Rows.Clear();

            if (StrAction == "Save")
            {
                if (SW.ChkRepeatDataThree("Tbl_Checklist", "CheckPoints", TxtCheckPoint.Text, "ModeofCheck", TxtModeOfChk.Text, "Specification", TxtSpecification.Text) == false)
                {                    
                    TxtCheckPoint.Text = "";
                    TxtModeOfChk.Text = "";
                    TxtSpecification.Text = "";
                    TxtCheckCode.Text = "";
                    return;
                }
                CodeGen();
            }
            else if (StrAction == "Update")
            {
                IncNo = Convert.ToInt32(TxtCheckCode.Text.Substring(2, 3));
            }
            dt = BL.MacChkList(TxtCheckCode.Text, TxtCheckPoint.Text, TxtModeOfChk.Text, TxtSpecification.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), IncNo, Type, cmbmtpye.Text, txttools.Text,txtfrom.Text,txtto.Text, txttotal.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                Clear1();
               // SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Maintenance", "Check List");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid("Show");
                FillGrid("Fill");
                TxtCheckPoint.Focus();
                if (FlxGrdMainChk.Rows.Count > 1)
                {
                    FillGrid("Show");
                    CmbPageSize.SelectedIndex = 1;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                    FillGrid("Fill");
                    TxtCheckPoint.Focus();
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
                    TxtCheckPoint.Focus();
                }
                WaterMark();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }    

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Check List");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                Clear1();
                //SW.SWCntrlsClear(this);
                CodeGen();
                StrAction = "Save";
                FillGrid("Show");
                TxtCheckPoint.Focus();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSCheckCode.Clear();
            FillGrid("Show");
            FillGrid("Fill");
            WaterMark();
            TxtCheckPoint.Focus();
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
           
            WaterMark();
        }

        private void button2_Click(object sender, EventArgs e)
        {
           
            if (TxtSCheckCode.Text != "Press F1 For Choose")
            {
                FillGrid("Textchanged");
               
            }
        }

        private void WaterMark()
        {
            //TxtSCheckCode.ForeColor = Color.LightGray;
            //TxtSCheckCode.Text = "Press F1 For Choose";
        }

        public void DisplayHeaderTable(String CheckCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectCheckMaster(CheckCode, "SelectHd", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtModeOfChk.Text = dt.Rows[0]["ModeofCheck"].ToString();
                TxtSpecification.Text = dt.Rows[0]["Specification"].ToString();   
            }
        }

        

        private void TxtCheckCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TxtCheckCode.ReadOnly = false;
            }
            else
            {
                TxtCheckCode.ReadOnly = true;
            }
        }

        private void TxtCheckCode_Leave(object sender, EventArgs e)
        {
            if (TxtCheckCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_Checklist", "CheckCode", TxtCheckCode.Text) == false)
                    {
                        TxtCheckCode.Text = "";

                        TxtCheckCode.Focus();
                    }
                }
            }
        }

        private void TxtCheckCode_Validated(object sender, EventArgs e)
        {
            if (TxtCheckCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatDataThree("Tbl_Checklist", "CheckPoints", TxtCheckPoint.Text, "ModeofCheck", TxtModeOfChk.Text, "Specification", TxtSpecification.Text) == false)
                    {
                        TxtCheckPoint.Text = "";
                        TxtModeOfChk.Text = "";
                        TxtSpecification.Text = "";
                        TxtCheckCode.Text = "";
                        return;
                    }
                }
            }
        }

        private void FrmMacChkList_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Check List");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
            //FillGrid("Show");
            FillGrid("Load");
            CodeGen();
            CmbPageSize.SelectedIndex = 0;

            if (FlxGrdMainChk.Rows.Count > 1)
            {
                //FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                //FillGrid("Fill");
            }
            else
            {
                //FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                //FillGrid("Fill");
            }
            new FormBorderizer(this.Controls);
            TxtCheckPoint.Focus();
            WaterMark();
        }

        private void FrmMacChkList_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Check List");
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Machine CheckList");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmMacChkList_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void TxtSCheckCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSCheckCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MacCheck");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkList");
            FrmV.ShowDialog(this);
        }

        private void TxtSCheckCode_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtSCheckCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false; 
        }

        private void TxtSCheckCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MacCheck");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkList");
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

        private void TxtSCheckCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MacCheck");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkList");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void BtnGet_Click(object sender, EventArgs e)
        { 
            if (TxtSCheckCode.Text != "")
            {
                FlxGrdMainChk.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectCheckMaster(TxtSCheckCode.Text, "SelectHd", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGrdMainChk.Rows.Add();
                        FlxGrdMainChk[i + 1, 1] = dt.Rows[i]["CheckCode"].ToString();
                        FlxGrdMainChk[i + 1, 2] = dt.Rows[i]["CheckPoints"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(FlxGrdMainChk);
            }
            
        }
        public void Clear1()
        {
            txtfrom.Text = "";
            txttotal.Text = "";
            txtto.Text = "";
            TxtSpecification.Clear();
            txttools.Clear();
            cmbmtpye.SelectedIndex = -1;
            TxtModeOfChk.Clear();
            TxtCheckPoint.Clear();
            TxtCheckCode.Clear();
        }

        private void FlxGrdMainChk_MouseClick(object sender, MouseEventArgs e)
        {
            if (FlxGrdMainChk.MouseRow > 0)
            {
                SW.SetFunctionalrights("Maintenance", "Check List");
                int selectedRow = FlxGrdMainChk.Row;
                if (FlxGrdMainChk.ColSel == 3)
                {
                    if (!SW.ChkReverseData("This CheckCode", "Tbl_MacChkDt", "CheckCode", Convert.ToString(FlxGrdMainChk[selectedRow, 1]), "", "", "CheckList Mapping"))
                    {
                        BtnSubmit.Enabled = false;
                    }
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DataTable dt1 = new DataTable();
                   // dt1 = BL.SelectCheckMaster(TxtSCheckCode.Text, "SelectHd", "", "");
                    TxtCheckCode.Text = Convert.ToString(FlxGrdMainChk[selectedRow, 1]);
                    dt1 = BL.SelectCheckMaster(TxtCheckCode.Text, "SelectHd", "", "");
                    if (dt1.Rows.Count > 0)
                    {
                        if (dt1.Rows[0]["MaintenanceType"].ToString() != "")
                        {
                            cmbmtpye.Text = dt1.Rows[0]["MaintenanceType"].ToString();
                        }
                        else
                        {
                            cmbmtpye.SelectedIndex=-1;
                        }
                        txttools.Text = dt1.Rows[0]["Tools"].ToString();
                        txtfrom.Text = dt1.Rows[0]["FromTime"].ToString();
                        txtto.Text = dt1.Rows[0]["ToTime"].ToString();
                        txttotal.Text = dt1.Rows[0]["TotalTime"].ToString();
                    }
                    
                    TxtCheckPoint.Text = Convert.ToString(FlxGrdMainChk[selectedRow, 2]);
                    if(BtnSubmit.Text=="&Update")
                    {
                    TxtCheckPoint.Enabled = false;
                    }
                    DisplayHeaderTable(Convert.ToString(FlxGrdMainChk[selectedRow, 1]), "SelectHd");
                    FlxGrdMainChk.Col = 2;
                }

                else if (FlxGrdMainChk.ColSel == 4)
                {
                    SW.SetFunctionalrights("Maintenance", "Check List");
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    if (SW.ChkReverseData("This CheckList Code", "Tbl_MacChkDt", "CheckCode", Convert.ToString(FlxGrdMainChk[selectedRow, 1]), "", "", "CheckList Mapping"))
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                                String DCheckcode = Convert.ToString(FlxGrdMainChk[selectedRow, 1]);
                                string TempCheckCode = SW.SWGet_Name("CheckCode", "Tbl_Checklist", "CheckCode", DCheckcode);
                                if (DCheckcode == TempCheckCode)
                                {
                                    Clear1();
                                   // SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectCheckMaster(Convert.ToString(FlxGrdMainChk[selectedRow, 1]), "Delete", "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");

                                        if (FlxGrdMainChk.Rows.Count > 1)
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
                                    MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                    FillGrid("Show");
                                    CmbPageSize.SelectedIndex = 1;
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
            FlxGrdMainChk.Col = 1;
        }

        private void TxtCheckPoint_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtCheckPoint, e);
            SW.DotValidate(TxtCheckPoint, e);
            SW.charValidate(TxtCheckPoint, e);
        }

        private void TxtModeOfChk_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtModeOfChk, e);
            SW.DotValidate(TxtModeOfChk, e);
            SW.charValidate(TxtModeOfChk, e);
          
        }

        private void TxtSpecification_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SpaceValidate(TxtSpecification, e);
            SW.DotValidate(TxtSpecification, e);
            SW.charValidate(TxtSpecification, e);            
        }

        private void TxtCheckPoint_Validated(object sender, EventArgs e)
        {
            //SW.TextValidate(TxtCheckPoint, 7, 150, "Check Point");
        }

        private void TxtModeOfChk_Validated(object sender, EventArgs e)
        {
           // SW.TextValidate(TxtModeOfChk, 7, 150, "Mode of Check");
        }

        private void TxtSpecification_Validated(object sender, EventArgs e)
        {
            //SW.TextValidate(TxtSpecification, 7, 150, "Specification");
        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void txtfrom_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, txtfrom);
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

        private void txtto_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, txtto);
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

        private void txtto_Validated(object sender, EventArgs e)
        {
            try
            {

                if (txtfrom.Text != "")
                {
                    if (txtto.Text != "")
                    {
                        if (txtto.Text.Length == 5)
                        {
                            DateTime DT1 = Convert.ToDateTime("01/01/2013 " + txtfrom.Text);
                            DateTime DT2 = Convert.ToDateTime("01/01/2013 " + txtto.Text);
                            if (DT1 > DT2)
                            {
                                MessageBox.Show("To Time Should be greater then From Time", CompanyName);
                                txtto.Clear();
                                txttotal.Clear();
                                txtto.Focus();
                                return;
                            }


                            TimeSpan TS = DT2 - DT1;
                           txttotal.Text = TS.ToString().Substring(0, 5);

                        }
                    }
                    else
                    {
                        MessageBox.Show("To Time Should not be Empty");

                    }
                }
                else
                {
                    MessageBox.Show("From Time Should not be Empty");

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

        private void txtto_Leave(object sender, EventArgs e)
        {
            //try
            //{
              
            //if (txtfrom.Text != "")
            //{
            //    if (txtto.Text != "")
            //    {
            //        if (txtto.Text.Length == 5)
            //        {
            //            DateTime DT1 = Convert.ToDateTime("01/01/2013 " + txtfrom.Text);
            //            DateTime DT2 = Convert.ToDateTime("01/01/2013 " + txtto.Text);
            //            if (DT1 > DT2)
            //            {
            //                MessageBox.Show("To Time Should be greater then From Time", CompanyName);
            //                txtto.Clear();
            //                txttotal.Clear();
            //                txtto.Focus();
            //                return;
            //            }


            //            TimeSpan TS = DT2 - DT1;
            //           txttotal.Text = TS.ToString().Substring(0, 5);
                  
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("To Time Should not be Empty");

            //    }
            //}
            //else
            //{
            //    MessageBox.Show("From Time Should not be Empty");

            //}
            // }
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtfrom_Leave(object sender, EventArgs e)
        {

        }

        //private void txtfrom_Validated(object sender, EventArgs e)
        //{
        //    try
        //    {

        //        if (txtfrom.Text != "")
        //        {
        //            if (txtto.Text != "")
        //            {
        //                if (txtto.Text.Length == 5)
        //                {
        //                    DateTime DT1 = Convert.ToDateTime("01/01/2013 " + txtfrom.Text);
        //                    DateTime DT2 = Convert.ToDateTime("01/01/2013 " + txtto.Text);
        //                    if (DT1 > DT2)
        //                    {
        //                        MessageBox.Show("To Time Should be greater then From Time", CompanyName);
        //                        txtto.Clear();
        //                        txttotal.Clear();
        //                        txtto.Focus();
        //                        return;
        //                    }


        //                    TimeSpan TS = DT2 - DT1;
        //                    txttotal.Text = TS.ToString().Substring(0, 5);

        //                }
        //            }
                    
        //        }
        //        else
        //        {
                    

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

        private void txttotal_Validated(object sender, EventArgs e)
        {
             
        }

        private void txttotal_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWTime(keyascii, txttotal );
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

        private void TxtCheckPoint_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtCheckPoint.ReadOnly = false;

                }
                else
                {
                    TxtCheckPoint.ReadOnly = true;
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

        private void TxtCheckPoint_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtCheckPoint.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_Checklist", "CheckPoints", TxtCheckPoint.Text) == false)
                        {
                            TxtCheckPoint.Text = "";
                            TxtCheckPoint.Focus();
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

     

        //private void txtto_TextChanged(object sender, EventArgs e)
        //{
        //    try
        //    {

        //    if (txtfrom.Text != "")
        //        {
        //            if (txtto.Text != "")
        //            {
        //                if (txtto.Text.Length == 5)
        //                {
        //                    DateTime DT1 = Convert.ToDateTime("01/01/2013 " + txtfrom.Text);
        //                    DateTime DT2 = Convert.ToDateTime("01/01/2013 " + txtto.Text);
        //                    if (DT1 > DT2)
        //                    {
        //                        MessageBox.Show("To Time Should be greater then From Time", CompanyName);
        //                        txtto.Clear();
        //                        txttotal.Clear();
        //                        txtto.Focus();
        //                        return;
        //                    }


        //                    TimeSpan TS = DT2 - DT1;
        //                   txttotal.Text = TS.ToString().Substring(0, 5);

        //                }
        //            }
        //            else
        //            {
        //              //  MessageBox.Show("To Time Should not be Empty");

        //            }
        //        }
        //        else
        //        {
        //           // MessageBox.Show("From Time Should not be Empty");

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
    }
}
