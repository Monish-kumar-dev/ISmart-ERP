using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Resources;
using SWOT_MFG;
using System.Data.SqlClient;
using System.Reflection;
using System.Globalization;
using System.IO;



namespace SWOT_MFG
{
    public partial class FrmMainGroupMaster : Form
    {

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

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
      
           
        public FrmMainGroupMaster()
        {
            InitializeComponent();
            SW.SWFormColor(this);     
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtMainGroupCode.Focus();
        }

        private void FrmMainGroupMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "Main Group");
            //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");

            new FormBorderizer(this.Controls);
            FillGrid("Fill");
          
            CmbPageSize.SelectedIndex = 0;
            if (GrdMainGroup.Rows.Count > 1)
            {
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "1");
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                FillGrid1();
            }
            else
            {
                FillGrid1();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "1");
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
               // TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                FillGrid1();
             }
            Autocomplete();
            WaterMark();
            TxtMainGroupCode.Focus();

            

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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCategoryMaster(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCategoryMaster(StrFlagtype);
            }
        }

        private void InsertCategoryMaster(String Type)
        {
            SW.ApplicationLog("1/MainGroupMaster/InsertCategoryMaster/15");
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

            dt = BL.CategoryMaster(TxtMainGroupCode.Text, TxtMainGroupName.Text, MdlAuto.StrUserName, SW.SWDateNow(), Type, BankSt);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show(""+ dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Main Group");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                FillGrid1();
                if (GrdMainGroup.Rows.Count > 1)
                {
                    CmbPageSize.SelectedIndex = 0;
                    //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "1");
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid1();
                    //TxtPageNo.Text = "1";
                }
                else
                {
                    FillGrid1();
                    CmbPageSize.SelectedIndex = 0;
                    //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "1");
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid1();
                    //TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    //TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                   
                }
              
                //SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                chkBankSt.Checked = false;
                TxtMainGroupCode.Focus();
                WaterMark();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
            SW.ApplicationLog("1/MainGroupMaster/InsertCategoryMaster/16");
        }

        private void TxtMainGroupCode_Validated(object sender, EventArgs e)
       {
           if (StrAction == "Save")
           {

               SW.TextValidate(TxtMainGroupCode, 2, 4, "Main Group Code");
               if (SW.ChkRepeatData("Tbl_MainGroup", "MainGroupCode", TxtMainGroupCode.Text))
               {

               }
               else
               {
                   TxtMainGroupCode.Clear();
                   TxtMainGroupCode.Focus();
               }
           }
              
           
        }

        private void TxtMainGroupName_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtMainGroupName, 3, 75, "Main Group Name");
            if (SW.ChkRepeatData("Tbl_MainGroup", "MainGroupName", TxtMainGroupName.Text))
            {
            }
            else
            {
                TxtMainGroupName.Text = "";
                TxtMainGroupName.Focus();
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "CategoryMaster":
                    SW.SWComSearch("PurchaseCallSearch", "MainGroupMaster", "CategoryMaster", "", "", "", "", "", "", "", "", "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            SW.ApplicationLog("1/MainGroupMaster/ShowRecords/15");
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CategoryMaster":
                    TxtSMainGroupCode.Text = FrmViewNew.listvar;
                    TxtSMainGroupName.Text = FrmViewNew.ListSubVar;
                    break;
            }
            SW.ApplicationLog("1/MainGroupMaster/ShowRecords/16");
        }

        private void TxtSMainGroupCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("CategoryMaster");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainGroupMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtMainGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            (e.KeyChar) = Char.ToUpper(e.KeyChar);
               SW.SpaceValidate(TxtMainGroupCode, e);
            SW.charValidate(TxtMainGroupCode, e);        
            
        }

        private void TxtMainGroupName_KeyPress(object sender, KeyPressEventArgs e)
               {
    
            (e.KeyChar) = Char.ToUpper(e.KeyChar);
            SW.SpaceValidate(TxtMainGroupName, e);
            SW.charValidate(TxtMainGroupName, e);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {        
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Main Group");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtMainGroupCode.Focus();
                    chkBankSt.Checked = false;
                    FillGrid("Fill");
                }      
        }

        private void FillGrid(string Event)
        {
            SW.ApplicationLog("1/MainGroupMaster/FillGrid/15");
            //GrdMainGroup.DataSource = null;
            //GrdMainGroup.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SelectCategoryMaster("", "FillGrid", "", "", "");
            }
            else if (Event == "Show")
            {
                dt = BL.SelectCategoryMaster("", "FillGrid", "", "", "");
            }
            else
            {
                dt = BL.SelectCategoryMaster(TxtSMainGroupCode.Text, "TextChanged","","","");
            }
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdMainGroup.Rows.Add();
                      
                //    GrdMainGroup[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
                //    GrdMainGroup[i + 1, 2]= dt.Rows[i]["MainGroupName"].ToString();

                //}
                GrdMainGroup.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdMainGroup);
            }
            if (dt.Rows.Count == 0)
            {
                GrdMainGroup.DataSource = dt;
                GrdMainGroup.Refresh();
            }
            SW.ApplicationLog("1/MainGroupMaster/FillGrid/16");

        }

        private void FillGrid1()
        {
            SW.ApplicationLog("1/MainGroupMaster/FillGrid/15");
            //GrdMainGroup.DataSource = null;
            //GrdMainGroup.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectCategoryMaster("", "FillGrid1", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
             if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdMainGroup.Rows.Add();
                //    GrdMainGroup[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    GrdMainGroup[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
                //    GrdMainGroup[i + 1, 2] = dt.Rows[i]["MainGroupName"].ToString();

                //}
                GrdMainGroup.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdMainGroup);
            }
             else
             {
                 GrdMainGroup.DataSource = dt;
                 GrdMainGroup.Refresh();
             }
        }


        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            TxtMainGroupCode.Clear();
            TxtMainGroupName.Clear();
            TxtSMainGroupCode.Clear();
            TxtSMainGroupName.Clear();
            chkBankSt.Checked = false;
            BtnSubmit.Text = "&Submit";
            StrAction = "Save";
            FillGrid("Show");
            WaterMark();
          
        }

        private void TxtSMainGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CategoryMaster");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainGroupMaster");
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

        private void TxtSMainGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CategoryMaster");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainGroupMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSMainGroupCode_Enter(object sender, EventArgs e)
        {
            if (TxtSMainGroupCode.Text == "Press F1 For Choose")
            {
                TxtSMainGroupCode.Text = "";
                TxtSMainGroupCode.ForeColor = Color.Black;
            }             
        }

        private void TxtSMainGroupCode_Leave(object sender, EventArgs e)
        {
            if (TxtSMainGroupCode.Text.Length == 0)
            {
                TxtSMainGroupCode.Text = "Press F1 For Choose";
                TxtSMainGroupCode.ForeColor = Color.LightGray;
            }      
        }

        public void Autocomplete()
        {
            SW.ApplicationLog("1/MainGroupMaster/Autocomplete/15");
            DataTable dt = new DataTable();
            dt = BL.SelectCategoryMaster("", "AutoComplete","","","");
            SW.SWSetAutoCompleteTextBox(TxtMainGroupName, dt);
            SW.ApplicationLog("1/MainGroupMaster/Autocomplete/16");
        }

        private void TxtSMainGroupCode_TextChanged(object sender, EventArgs e)
        {

                //FillGrid1();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "2");
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                TxtPageNo_TextChanged("", e);
          
        }

        private void FrmMainGroupMaster_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete="1";
        }

        public void Save()
        {
            if (SW.ValidateForm(this) && SW.ChkReverseData("This Main Group", "Tbl_ItemSubGroup", "MainGroupCode", TxtMainGroupCode.Text, "", "", "Sub Group Master"))
            {

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    Autocomplete();
                }

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid1();
        }

      
        private void CalculateTotalPages(int PageSize,String Event)
        {
            SW.ApplicationLog("1/MainGroupMaster/CalculateTotalPages/15");
            if (Event == "1")
            {
                dt = BL.SelectCategoryMaster(TxtSMainGroupCode.Text, "FillGrid", "", "", "");
            }
            //else
            //{
            //    dt = BL.SelectCategoryMaster(TxtSMainGroupCode.Text, "TextChanged", "", "", "");
            //}
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) 
            {
                this.TotalPage += 1;
            }
            SW.ApplicationLog("1/MainGroupMaster/CalculateTotalPages/16");
           
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();
            }          
           
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid1();

            }

        }

        //private void FillData(DataTable dt)
        //{
        //    SW.ApplicationLog("1/MainGroupMaster/FillData/15");
        //    GrdMainGroup.Rows.Count = 1;
        //    if (dt.Rows.Count > 0)
        //    {
        //        for (int i = 0; i < dt.Rows.Count; i++)
        //        {
        //            GrdMainGroup.Rows.Add();
        //            GrdMainGroup[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
        //            GrdMainGroup[i + 1, 2] = dt.Rows[i]["MainGroupName"].ToString();
        //        }
                      
        //        SW.SWRowHeaderNocomp(GrdMainGroup);
        //    }
        //    SW.ApplicationLog("1/MainGroupMaster/FillData/16");
        //}

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdMainGroup.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid1();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                    //TxtPageNo.Text = "1";
                }
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdMainGroup.Rows.Count != 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage > 0)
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
            if (GrdMainGroup.Rows.Count != 1)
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

        private void GrdMainGroup_Click(object sender, EventArgs e)
        {
           
            
        }

        private void FrmMainGroupMaster_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Main Group");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtMainGroupName_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtMainGroupCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                TxtMainGroupCode.ReadOnly = true;
            }
            else
            {
                TxtMainGroupCode.ReadOnly = false;
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid("Fill");
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text),"");
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                //TxtPageNo.Text = "1";
            }

            FillGrid1();
            TxtPageNo_Validated("", e);
            
          WaterMark();

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
        private void WaterMark()
        {

            TxtSMainGroupCode.ForeColor = Color.LightGray;
            TxtSMainGroupCode.Text = "Press F1 For Choose";
            this.TxtSMainGroupCode.Leave += new System.EventHandler(this.TxtSMainGroupCode_Leave);
            this.TxtSMainGroupCode.Enter += new System.EventHandler(this.TxtSMainGroupCode_Enter);
        }

        private void TxtMainGroupCode_Click(object sender, EventArgs e)
        {
            if (StrAction == "Update")
            {
                TxtMainGroupCode.ReadOnly = true;
            }  
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (TxtSMainGroupCode.Text != "Press F1 For Choose")
            {
                FillGrid("TextChange");
            }
        
        }

        private void GrdMainGroup_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdMainGroup.MouseRow > 0)
            {
                    int selectedRow = GrdMainGroup.Row;

                    if (GrdMainGroup.ColSel == 3)
                    {
                        SW.ApplicationLog("1/MainGroupMaster/GrdMainGroup_Click/update/15");
                      
                        SW.SetFunctionalrights("Purchase", "Main Group");
                        StrAction = "Update";
                        TxtMainGroupCode.Text = Convert.ToString(GrdMainGroup[selectedRow, 1]);
                        TxtMainGroupName.Text = Convert.ToString(GrdMainGroup[selectedRow, 2]);
                        SW.SWFormButtonStatus(this, "Update");
                        string Flag = SW.SWGet_Name("BankSt", "Tbl_MainGroup", "MainGroupCode", Convert.ToString(GrdMainGroup[selectedRow, 1]));
                        if (Flag == "1")
                        {
                            chkBankSt.Checked = true;
                        }
                        else
                        {
                            chkBankSt.Checked = false;
                        }
                        GrdMainGroup.Col = 1;
                        SW.ApplicationLog("1/MainGroupMaster/GrdMainGroup_Click/update/16");
                    }


                    else if (GrdMainGroup.ColSel == 4)
                    {
                        SW.ApplicationLog("1/MainGroupMaster/GrdMainGroup_Click/Delete/15");
                        SW.SetFunctionalrights("Purchase", "Main Group");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Main Group", "Tbl_ItemSubGroup", "MainGroupCode", Convert.ToString(GrdMainGroup[selectedRow, 1]), "", "", "Sub Group Master"))
                        {

                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                GrdMainGroup.Col = 1;
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectCategoryMaster(Convert.ToString(GrdMainGroup[selectedRow, 1]), "Delete", MdlAuto.StrUserName, "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    if (GrdMainGroup.Rows.Count > 1)
                                    {
                                        CmbPageSize.SelectedIndex = 1;
                                        CmbPageSize.SelectedIndex = 0;
                                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "1");
                                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                        FillGrid1();
                                       // TxtPageNo.Text = "1";
                                        FillGrid("Fill");
                                    }
                                    else
                                    {
                                        FillGrid1();
                                        CmbPageSize.SelectedIndex = 0;
                                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text), "1");
                                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                        FillGrid1();
                                        //TxtPageNo.Text = "1";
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
                                SW.SWCntrlsClear(this);
                                FillGrid("Fill");
                                Autocomplete();
                            }
                            GrdMainGroup.Col = 1;
                        }
                        GrdMainGroup.Col = 1;
                        SW.ApplicationLog("1/MainGroupMaster/GrdMainGroup_Click/Delete/15");
                    }
                }
            }
       

       


     

    }
}
