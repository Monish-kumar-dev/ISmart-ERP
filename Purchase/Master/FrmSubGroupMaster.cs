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
    public partial class 
        FrmSubGroupMaster : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0; 

        public FrmSubGroupMaster()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtMainGroupCode.Focus();
            Autocomplete();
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
            SW.ApplicationLog("1/ sub Group Master/Callsearch/15");
            switch (_strOpt)
            {
                case "GroupMaster":
                    SW.SWComSearch("PurchaseCallSearch", "SUBGROUPMASTER", "GroupMaster", "", "", "", "", "", "", "", "", "");
                    break;
                case "MainGroupMaster":
                    SW.SWComSearch("PurchaseCallSearch", "SUBMAINGROUPMASTER", "MainGroupMaster", "", "", "", "", "", "", "", "", "");
                    break;
                    
            }
            SW.ApplicationLog("1/ sub Group Master/Callsearch/16");
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "GroupMaster":
                    SW.ApplicationLog("1/ sub Group Master/GroupMaster/15");
                    TxtSSubGroupName.Text = FrmViewNew.ListSubVar;
                    TxtSSubGroup.Text = FrmViewNew.ListSubVar1;
                    SW.ApplicationLog("1/ sub Group Master/GroupMaster/16");
                    break;

                case "MainGroupMaster":
                    SW.ApplicationLog("1/ sub Group Master/MainGroupMaster/15");
                    TxtMainGroupCode.Text = FrmViewNew.listvar;
                    TxtMainGroupName.Text = FrmViewNew.ListSubVar;
                    SW.ApplicationLog("1/ sub Group Master/MainGroupMaster/16");
                    break;
            }
        }

        public void Autocomplete()
        {
            SW.ApplicationLog("1/ sub Group Master/Autocomplete/15");  
            DataTable dt = new DataTable();
            dt = BL.SelectGroupMaster("", "AutoComplete", "","","","");
            SW.SWSetAutoCompleteTextBox(TxtGrpName, dt);
            SW.ApplicationLog("1/ sub Group Master/Autocomplete/16");   
        }

        private void FillGrid( string Event)
        {
            SW.ApplicationLog("1/ sub Group Master/FillGrid/15");   
            con = SW.SwotConnection();
            con.Open();
           // c1FlexGrid1Earn.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SelectGroupMaster("", "FillGrid", "", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
          
             else if(Event=="Textchanged")
            {
                dt = BL.SelectGroupMaster(TxtSSubGroupName.Text, "TextChanged", "", "","","");
                
            } 
            else if (Event == "Show")
            {
                dt = BL.SelectGroupMaster("", "Show", "", "","","");
            }
            else if (Event == "Main")
            {
                dt = BL.SelectGroupMaster("", "Main", TxtMainGroupCode.Text, "", "", "");
            }

            //FillData(dt);
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    c1FlexGrid1Earn.Rows.Add();
                //    c1FlexGrid1Earn[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    c1FlexGrid1Earn[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
                //    c1FlexGrid1Earn[i + 1, 2] = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", Convert.ToString(c1FlexGrid1Earn[i + 1, 1]));
                //    c1FlexGrid1Earn[i + 1, 3] = dt.Rows[i]["SubGroupCode"].ToString();
                //    c1FlexGrid1Earn[i + 1, 4] = dt.Rows[i]["SubGroupName"].ToString();

                //}
                c1FlexGrid1Earn.DataSource = dt;
                SW.SWRowHeaderNocomp(c1FlexGrid1Earn);
            }
            if (dt.Rows.Count == 0)
            {
                c1FlexGrid1Earn.DataSource = dt;
                c1FlexGrid1Earn.Refresh();
            }

       SW.ApplicationLog("1/ sub Group Master/FillGrid/16");  
            
            
        }
        private void FillData(DataTable dt)
        {
            SW.ApplicationLog("1/ sub Group Master/FillData/15");  
            //c1FlexGrid1Earn.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    c1FlexGrid1Earn.Rows.Add();
                //    c1FlexGrid1Earn[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    c1FlexGrid1Earn[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
                //    c1FlexGrid1Earn[i + 1, 2] = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", Convert.ToString(c1FlexGrid1Earn[i + 1, 1]));
                //    c1FlexGrid1Earn[i + 1, 3] = dt.Rows[i]["SubGroupCode"].ToString();
                //    c1FlexGrid1Earn[i + 1, 4] = dt.Rows[i]["SubGroupName"].ToString();

                //}
                c1FlexGrid1Earn.DataSource = dt;
                SW.SWRowHeaderNocomp(c1FlexGrid1Earn);
            }
            SW.ApplicationLog("1/ sub Group Master/FillData/16"); 
        }
  
        private void FrmSubGroupMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "Sub Group");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);
            FillGrid("Fill");
            FillGrid("FillGrid");
            CmbPageSize.SelectedIndex = 0;
           
            if (c1FlexGrid1Earn.Rows.Count > 1)
            {
                FillGrid("FillGrid");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                FillGrid("Fill");
            }
            else
            {
                FillGrid("Fill");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
                //TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                FillGrid("FillGrid");
            }
            new FormBorderizer(this.Controls);
            TxtMainGroupCode.Focus();
            WaterMark();
           
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectGroupMaster("", "Show", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void BtnGo_Click(object sender, EventArgs e)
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
                //TxtPageNo.Text = "1";
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (c1FlexGrid1Earn.Rows.Count > 1)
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
            if (c1FlexGrid1Earn.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

       
          

      

        private void txtPageSize_Validated(object sender, EventArgs e)
        {
            
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
           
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
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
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
                if (StrAction == "Save")
                {
                if (SW.ChkRepeatDataTwo("Tbl_ItemsubGroup", "SubGroupCode", TxtGrpCode.Text, "MainGroupCode", TxtMainGroupCode.Text) == false)
                {
                    TxtGrpCode.Text = "";
                    TxtGrpCode.Focus();
                    return;
                   
                }
                }
                
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    Autocomplete();
                }
                
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertSubGroupMaster(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertSubGroupMaster(StrFlagtype);
            }
        }


        private void InsertSubGroupMaster(String Type)
        {
            SW.ApplicationLog("1/ sub Group Master/InsertSubGroupMaster/15"); 
            dt.Rows.Clear();

            int BankSt = 0;
            if (chkBankSt.Checked == true)
            {
                BankSt = 1;
            }
            else
            {
                BankSt = 0;
            }
            dt = BL.GroupMaster(TxtGrpCode.Text, TxtGrpName.Text, SWOT_MFG.MdlAuto.StrUserName,
            SW.SWDateNow(), Type, TxtMainGroupCode.Text, BankSt);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SetFunctionalrights("Purchase", "Sub Group");
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                FillGrid("Fill");
            
                if (c1FlexGrid1Earn.Rows.Count > 1)
                {
                    FillGrid("Fill");
                    CmbPageSize.SelectedIndex = 1;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                   // TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                    
                }
                else
                {
                    FillGrid("Fill");
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    //TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                }
              
                TxtMainGroupCode.Focus();
                chkBankSt.Checked = false;
                WaterMark();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
            SW.ApplicationLog("1/ sub Group Master/InsertSubGroupMaster/16"); 
        }
        private void TxtMainGroupCode_TextChanged(object sender, EventArgs e)
        {
            if (TxtMainGroupCode.Text != "" && TxtGrpCode.Text == "")
            {
                FillGrid("Main");
                
            }
        }

     
        private void TxtMainGroupCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("MainGroupMaster");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubGroupMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtMainGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainGroupMaster");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubGroupMaster");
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

        private void TxtMainGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MainGroupMaster");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubGroupMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtMainGroupCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void TxtMainGroupCode_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void TxtGrpCode_KeyDown(object sender, KeyEventArgs e)
        {
         

            if (BtnSubmit.Text != "&Submit")
            {

                e.Handled = true;
            }
        }

        private void TxtGrpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
          
            if (e.KeyChar == ' ') e.Handled = true;
            e.KeyChar = Char.ToUpper(e.KeyChar);

            SW.charValidate(TxtGrpCode, e);


          }

        private void TxtGrpCode_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtGrpCode, 2, 4, "SubGroup Code");
            if (TxtGrpCode.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_ItemsubGroup", "SubGroupCode", TxtGrpCode.Text, "MainGroupCode", TxtMainGroupCode.Text) == false)
                    {
                        TxtGrpCode.Text = "";
                        TxtGrpCode.Focus();
                    }
                }
            }
         
        }

        private void TxtGrpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (MdlAuto.CompanyName == "Sri Sivasakthi Auto Ancillaries Madras P Ltd")
            {

                e.KeyChar = Char.ToUpper(e.KeyChar);
            }
            else
            {

                e.KeyChar = Char.ToUpper(e.KeyChar);
                SW.SpaceValidate(TxtGrpName, e);
                SW.charValidate(TxtGrpName, e);
            }


        }

        private void TxtGrpName_Validated(object sender, EventArgs e)
        {

            if (MdlAuto.CompanyName == "Sri Sivasakthi Auto Ancillaries Madras P Ltd")
            {
                if (TxtMainGroupCode.Text == "")
                {
                    if (TxtGrpName.Text != "")
                    {
                        MessageBox.Show("Please Select the MainGroup", SW.strCompanyName);
                        TxtGrpName.Clear();
                        TxtMainGroupCode.Focus();
                    }
                }
                if (TxtGrpName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_ItemsubGroup", "SubGroupName", TxtGrpName.Text, "MainGroupCode", TxtMainGroupCode.Text) == false)
                        {
                            TxtGrpName.Text = "";
                            TxtGrpName.Focus();
                        }
                    }
                }


                if (TxtGrpName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (TxtGrpName.Text.ToUpper() == TxtMainGroupName.Text.ToUpper())
                        {
                            MessageBox.Show("Main Group and Sub Group Should Not Be Same", SW.strCompanyName);
                            TxtGrpName.Text = "";
                            TxtGrpName.Focus();
                        }
                    }
                }
            }
            else
            {
                SW.TextValidate(TxtGrpName, 3, 75, "SubGroup Name");

                if (TxtMainGroupCode.Text == "")
                {
                    if (TxtGrpName.Text != "")
                    {
                        MessageBox.Show("Please Select the MainGroup", SW.strCompanyName);
                        TxtGrpName.Clear();
                        TxtMainGroupCode.Focus();
                    }
                }
                if (TxtGrpName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatDataTwo("Tbl_ItemsubGroup", "SubGroupName", TxtGrpName.Text, "MainGroupCode", TxtMainGroupCode.Text) == false)
                        {
                            TxtGrpName.Text = "";
                            TxtGrpName.Focus();
                        }
                    }
                }


                if (TxtGrpName.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (TxtGrpName.Text.ToUpper() == TxtMainGroupName.Text.ToUpper())
                        {
                            MessageBox.Show("Main Group and Sub Group Should Not Be Same", SW.strCompanyName);
                            TxtGrpName.Text = "";
                            TxtGrpName.Focus();
                        }
                    }
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Purchase", "Sub Group");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid("Fill");
                TxtMainGroupCode.Focus();
                Autocomplete();
                chkBankSt.Checked = false;

            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtMainGroupCode.Clear();
            TxtMainGroupName.Clear();
            chkBankSt.Checked = false;
            TxtGrpCode.Clear();
            TxtGrpName.Clear();
            TxtSSubGroupName.Clear();
            TxtSSubGroup.Clear();
            BtnSubmit.Text = "&Submit";
            StrAction = "Save";
            FillGrid("Show");
            WaterMark();
        }

        private void TxtSSubGroupName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("GroupMaster");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubGroupMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtSSubGroupName_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("GroupMaster");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubGroupMaster");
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

        private void TxtSSubGroupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("GroupMaster");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SubGroupMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSSubGroupName_Enter(object sender, EventArgs e)
        {
            if (TxtSSubGroupName.Text == "Press F1 For Choose")
            {
                TxtSSubGroupName.Text = "";
                TxtSSubGroupName.ForeColor = Color.Black;
            }          
        }

        private void TxtSSubGroupName_TextChanged(object sender, EventArgs e)
        {
           
        }
        private void c1FlexGrid1Earn_Click(object sender, EventArgs e)
        {
           
        }

        private void FrmSubGroupMaster_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void FrmSubGroupMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Sub Group");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
           
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                //TxtPageNo.Text = "1";
            }

            FillGrid("Fill");
            TxtPageNo_Validated("", e);
           
            WaterMark();
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void TxtGrpCode_Click(object sender, EventArgs e)
        {
        if (StrAction == "Update")
        {
            TxtGrpCode.ReadOnly = true;
        }  
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SW.ApplicationLog("1/ sub Group Master/TxtSSubGroupName_TextChanged/15");
            if (TxtSSubGroupName.Text != "Press F1 For Choose")
            {
                FillGrid("Textchanged");
                SW.ApplicationLog("1/ sub Group Master/TxtSSubGroupName_TextChanged/16");
            }
        }

        private void TxtSSubGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtSSubGroupName.Text.Length == 0)
            {
                TxtSSubGroupName.Text = "Press F1 For Choose";
                TxtSSubGroupName.ForeColor = Color.LightGray;
            }   
        }
        private void WaterMark()
        {

            TxtSSubGroupName.ForeColor = Color.LightGray;
            TxtSSubGroupName.Text = "Press F1 For Choose";
            this.TxtSSubGroupName.Leave += new System.EventHandler(this.TxtSSubGroupName_Leave);
            this.TxtSSubGroupName.Enter += new System.EventHandler(this.TxtSSubGroupName_Enter);
        }

        private void c1FlexGrid1Earn_MouseClick(object sender, MouseEventArgs e)
        {
            if (c1FlexGrid1Earn.MouseRow > 0)
            {

                int selectedRow = c1FlexGrid1Earn.Row;
                if (c1FlexGrid1Earn.ColSel == 5)
                {
                    SW.ApplicationLog("1/ sub Group Master/Update/15");
                    SW.SetFunctionalrights("Purchase", "Sub Group");
                    StrAction = "Update";
                    SW.SWFormButtonStatus(this, "Update");
                    TxtGrpCode.ReadOnly = true;
                    TxtGrpCode.Text = Convert.ToString(c1FlexGrid1Earn[selectedRow, 3]);
                    TxtGrpName.Text = Convert.ToString(c1FlexGrid1Earn[selectedRow, 4]);
                    TxtGrpCode.ReadOnly = true;
                    TxtMainGroupCode.Text = Convert.ToString(c1FlexGrid1Earn[selectedRow, 1]);
                    TxtMainGroupName.Text = Convert.ToString(c1FlexGrid1Earn[selectedRow, 2]);
                    string Flag = SW.SWGet_NameTwo("BankSt", "Tbl_ItemSubGroup", "MainGroupCode", Convert.ToString(c1FlexGrid1Earn[selectedRow, 1]), "SubGroupCode", Convert.ToString(c1FlexGrid1Earn[selectedRow, 3]));
                    if (Flag == "1")
                    {
                        chkBankSt.Checked = true;
                    }
                    else
                    {
                        chkBankSt.Checked = false;
                    }



                    SW.ApplicationLog("1/ sub Group Master/Update/16");
                    c1FlexGrid1Earn.Col = 2;

                }

                else if (c1FlexGrid1Earn.ColSel == 6)
                {
                    SW.ApplicationLog("1/ sub Group Master/Delete/15");
                    SW.SetFunctionalrights("Purchase", "Sub Group");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allowed", CompanyName);
                        return;
                    }
                    c1FlexGrid1Earn.Col = 1;
                    if (SW.ChkReverseData("This Sub Group", "Tbl_ItemHd", "SubGroup", Convert.ToString(c1FlexGrid1Earn[selectedRow, 3]), "", "", "Item Master"))
                    {

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            SW.SWCntrlsClear(this);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                           
                           
                            chkBankSt.Checked = false;
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectGroupMaster(Convert.ToString(c1FlexGrid1Earn[selectedRow, 3]), "Delete", Convert.ToString(c1FlexGrid1Earn[selectedRow, 1]), MdlAuto.StrUserName, "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                               
                                if (c1FlexGrid1Earn.Rows.Count > 1)
                                {
                                    FillGrid("FillGrid");
                                    FillGrid("Fill");
                                    CmbPageSize.SelectedIndex = 1;
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    //TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = false;
                                }
                                else
                                {
                                    FillGrid("Fill");
                                   // TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = true;
                                    BtnFirst.Visible = false;
                                    BtnLast.Visible = false;
                                    BtnPrevious.Visible = false;
                                    BtnNext.Visible = false;
                                    //TxtPageNo.Text = "1";
                                    TxtPageNo.ReadOnly = true;
                                }
                            }

                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }

                          
                           
                            Autocomplete();
                        }
                    }
                    SW.ApplicationLog("1/ sub Group Master/Delete/16");
                    c1FlexGrid1Earn.Col = 2;
                    TxtMainGroupCode.Focus();
                }
            }
            c1FlexGrid1Earn.Col = 1;
        }

        private void TxtMainGroupName_TextChanged(object sender, EventArgs e)
        {

        }
           
        


    }
}