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
using System.Globalization;
using System.IO;

namespace SWOT_MFG
{
    public partial class IncentiveMaster : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String  StrErrorResult;
        DataTable dt = new DataTable();
        String StrAction, ErrorResult,ShowRecord = "";
        int _intIncNo;
        DataTable PageDt = new DataTable();
        String TmpInc;
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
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
        public IncentiveMaster()
        {
            InitializeComponent();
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

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }
         private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_Incentive", "incno", "", "", "", "");
                TmpInc = Convert.ToString(String.Format("{0:D3}", _intIncNo));
                TxtIncentiveCode.Text = "INC" + TmpInc + "/" + SWOT_MFG.MdlAuto.StrAccYear;
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                TxtIncentiveCode.ForeColor = Color.Black;
                TxtIncmat.Text = TmpInc;
            }
        }

        private void TxtCompCode_TextChanged(object sender, EventArgs e)
        {
        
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
            if (StrAction == "Save")
            {
                CodeGen();
            }

            dt = BL.Incentiveinsert(TxtIncentiveCode.Text, TxtIncentiveName.Text, MdlAuto.StrAccYear, TxtIncmat.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + "'" + TxtIncentiveCode.Text + "'" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Warehouse", "Incentive Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtPageNo.Text = "1";
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                FillGrid("FillGrid1");
                WaterMark();
                FillGrid("FillGrid");
            }

            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
           
        }
         private void FillGrid(string Event)
         {
             try
             {
                 DataTable Filldt = new DataTable();
                 ShowRecord = "Cancel";
                 FlxGrdIncentive.Rows.Count = 1;
                 if (Event == "FillGrid1")
                 {
                     Filldt = BL.SelectIncentive(TxtIncentiveCode.Text, "FillGrid1", "","", CurrentPageIndex.ToString(), CmbPageSize.Text);
                 }
                  if (Event == "FillGrid")
                 {
                     Filldt = BL.SelectIncentive("", "FillGrid", "", "", "", "");
                 }

                  else if (Event == "TextChanged")
                  {
                      Filldt = BL.SelectIncentive(TxtSIncentiveCode.Text, "TextChanged", "", "", "", "");
                  }
                 if (Filldt.Rows.Count > 0)
                 {
                     for (int i = 0; i < Filldt.Rows.Count; i++)
                     {
                         FlxGrdIncentive.Rows.Add();
                         //if (Event == "FillGrid1")
                         //{
                         FlxGrdIncentive[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                         //}
                         FlxGrdIncentive[i + 1, 1] = Filldt.Rows[i]["IncentiveCode"].ToString();
                         FlxGrdIncentive[i + 1, 2] = Filldt.Rows[i]["IncentiveName"].ToString();
                         FlxGrdIncentive[i + 1, 5] = Filldt.Rows[i]["incno"].ToString();
                     }
                     //SW.SWRowHeaderNocomp(FlxGrdIncentive);
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }
       

         private void FlxGrdIncentive_MouseClick(object sender, MouseEventArgs e)
         {
             if (FlxGrdIncentive.MouseRow > 0)
             {
                 int selectedRow = FlxGrdIncentive.Row;

                 if (FlxGrdIncentive.ColSel == 3)
                 {
                     
                     SW.ApplicationLog("1/MainGroupMaster/GrdMainGroup_Click/update/15");
                     SW.SetFunctionalrights("Warehouse", "Incentive Details");
                     StrAction = "Update";
                     TxtIncentiveCode.Text = Convert.ToString(FlxGrdIncentive[selectedRow, 1]);
                     TxtIncentiveName.Text = Convert.ToString(FlxGrdIncentive[selectedRow, 2]);
                     TxtIncmat.Text = Convert.ToString(FlxGrdIncentive[selectedRow, 5]);
                     SW.SWFormButtonStatus(this, "Update");
                     FlxGrdIncentive.Col = 1;

                 }


                 else if (FlxGrdIncentive.ColSel == 4)
                 {
                     if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                     {
                         SW.SetFunctionalrights("Warehouse", "Incentive Details");
                         FlxGrdIncentive.Col = 1;
                         String StrDeleteErrorResult;
                         DataTable DeleteDtData = new DataTable();
                         DeleteDtData = BL.SelectIncentive(Convert.ToString(FlxGrdIncentive[selectedRow, 1]), "Delete","", SWOT_MFG.MdlAuto.StrUserName, "", "");
                         StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                         if (StrDeleteErrorResult == "No Error")
                         {
                             MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                             SW.SWCntrlsClear(this);
                             StrAction = "Save";
                             SW.SWFormButtonStatus(this, "Save");
                         }
                         else
                         {
                             MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                         }
                         FillGrid("FillGrid1");

                         if (FlxGrdIncentive.Rows.Count > 1)
                         {
                             TxtPageNo.Text = "1";
                             TxtPageNo.ReadOnly = false;
                         }
                         else
                         {
                             TxtPageNo.Text = "1";
                             TxtPageNo.ReadOnly = true;

                         }
                         CmbPageSize.SelectedIndex = 0;
                         this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                         Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                         this.CurrentPageIndex = 1;
                         TxtPageNo.Text = CurrentPageIndex.ToString();
                         FillGrid("FillGrid1");
                     }
                 }
             }
         }
         public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
         {
             switch (SWOT_MFG.MdlAuto.Tmpfield)
             {
                 case "IncentMaster":
                     TxtSIncentiveCode.Text=FrmViewNew.listvar;
                     break;
             }
         }

         private void BtnShowAll_Click(object sender, EventArgs e)
         {
             TxtSIncentiveCode.Clear();
             FillGrid("FillGrid");
             WaterMark();
         }
         private void WaterMark()
         {

             TxtSIncentiveCode.ForeColor = Color.LightGray;
             TxtSIncentiveCode.Text = "Press F1 For Choose";
             this.TxtSIncentiveCode.Leave += new System.EventHandler(this.TxtSIncentiveCode_Leave);
             this.TxtSIncentiveCode.Enter += new System.EventHandler(this.TxtSIncentiveCode_Enter);
         }

         private void TxtSIncentiveCode_Enter(object sender, EventArgs e)
         {
             if (TxtSIncentiveCode.Text == "Press F1 For Choose")
             {
                 TxtSIncentiveCode.Text = "";
                 TxtSIncentiveCode.ForeColor = Color.Black;
             }     
         }

         private void TxtSIncentiveCode_Leave(object sender, EventArgs e)
         {
             if (TxtSIncentiveCode.Text.Length == 0)
             {
                 TxtSIncentiveCode.Text = "Press F1 For Choose";
                 TxtSIncentiveCode.ForeColor = Color.LightGray;
             }      
         }

         public void Callsearch(string _strOpt)
         {
             switch (_strOpt)
             {
                 case "IncentMaster":
                     SW.SWComSearch("ServiceCallsearch2", "Incentive", "IncentMaster", "", "", "", "", "", "", "", "", "");
                     break;

             }
         }

         private void TxtSIncentiveCode_DoubleClick(object sender, EventArgs e)
         {
             Callsearch("IncentMaster");
             SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Incentive");
             FrmV.ShowDialog(this);
         }

         private void TxtSIncentiveCode_KeyPress(object sender, KeyPressEventArgs e)
         {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
             {
                 Callsearch("IncentMaster");
                 SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Incentive");
                 FrmV.ShowDialog(this);
                 e.Handled = true;
             }
             e.Handled = true;
         }

         private void TxtSIncentiveCode_KeyDown(object sender, KeyEventArgs e)
         {

             if (e.KeyCode != Keys.Escape)
             {
                 int keyCode = (int)Keys.F1;
                 if ((int)e.KeyCode == keyCode)
                 {
                     Callsearch("IncentMaster");
                     SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Incentive");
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

         private void BtnPrevious_Click(object sender, EventArgs e)
         {
             this.CurrentPageIndex = 1;
             TxtPageNo.Text = CurrentPageIndex.ToString();
             FillGrid("FillGrid1");
         }

         private void BtnFirst_Click(object sender, EventArgs e)
         {
             if (this.CurrentPageIndex > 1)
             {
                 this.CurrentPageIndex--;
                 TxtPageNo.Text = CurrentPageIndex.ToString();
                 FillGrid("FillGrid1");
             }
         }

         private void BtnNext_Click(object sender, EventArgs e)
         {
             if (this.CurrentPageIndex < this.TotalPage)
             {
                 this.CurrentPageIndex++;
                 TxtPageNo.Text = CurrentPageIndex.ToString();
                 FillGrid("FillGrid1");

             }
         }

         private void BtnLast_Click(object sender, EventArgs e)
         {

             this.CurrentPageIndex = TotalPage;
             TxtPageNo.Text = CurrentPageIndex.ToString();
             FillGrid("FillGrid1");
         }

         private void BtnGo_Click(object sender, EventArgs e)
         {
             if (FlxGrdIncentive.Rows.Count > 1)
             {

                 if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                 {
                     if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                     {
                         CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                         FillGrid("FillGrid1");
                     }
                 }
                 else
                 {
                     MessageBox.Show("Page Number Should Not be Empty");
                 }
             }
         }

         private void TxtPageNo_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 if (FlxGrdIncentive.Rows.Count > 1)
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
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                 this.CurrentPageIndex =1;
                 Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                 if (this.TotalPage > 0)
                 {
                     TxtPageNo.Text = "1";
                 }
                 FillGrid("FillGrid1");
                 TxtPageNo_Validated("", e);
                 BtnShowAll.Focus();
                 TxtSIncentiveCode.Clear();
                 WaterMark();
                
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtPageNo_Validated(object sender, EventArgs e)
         {
             if (FlxGrdIncentive.Rows.Count > 1)
             {
                 if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                 {
                     SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                 }
             }
         }
         private void CalculateTotalPages(int PageSize)
         {
             try
             {

                 PageDt = BL.SelectIncentive("", "FillGrid", "",  MdlAuto.StrAccYear, "", "");
              
                 int rowCount = PageDt.Rows.Count;
                 this.TotalPage = rowCount / PageSize;
                 if (rowCount % PageSize > 0) // if remainder is more than  zero 
                 {
                     this.TotalPage += 1;
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
         {
             SW.PageNoNumeric(TxtPageNo, e);
         }

         private void BtnCancel_Click(object sender, EventArgs e)
         {
             StrAction = "Cancel";
             if (SW.SWCallSave(this, StrAction))
             {
                 SW.SetFunctionalrights("Warehouse", "Incentive Details");
                 StrAction = "Cancel";
                 SW.SWFormButtonStatus(this, StrAction);
                 SW.SWCntrlsClear(this);
                 StrAction = "Save";
                 TxtIncentiveCode.Focus();
             }      
         }

         private void button2_Click(object sender, EventArgs e)
         {
             if (TxtSIncentiveCode.Text != "Press F1 For Choose")
             {
                 FillGrid("TextChanged");
             }
          
         }

         private void IncentiveMaster_Load(object sender, EventArgs e)
         {
             CmbPageSize.SelectedIndex = 0;
             this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
             Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             TxtPageNo.Text = "1";
             SW.SWRowHeaderNocomp(FlxGrdIncentive);
             TxtIncentiveName.Focus();
             FillGrid("FillGrid1");
             SW.SetFunctionalrights("Warehouse", "Incentive Details");
             StrAction = "Save";
             SW.SWFormButtonStatus(this, "Save");   


         }

         private void TxtSIncentiveCode_TextChanged(object sender, EventArgs e)
         {
             FillGrid("FillGrid");
             CmbPageSize.SelectedIndex = 0;
             this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
             Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             TxtPageNo.Text = "1";
             TxtPageNo_TextChanged("", e);
            
         }

         private void IncentiveMaster_Activated(object sender, EventArgs e)
         {
             MdlAuto.StrUpate = "1";
             MdlAuto.StrDelete = "1";
         }

         private void TxtIncentiveName_Leave(object sender, EventArgs e)
         {
             SW.TextValidate(TxtIncentiveName, 3, 75, "Incentive Name");
             if (SW.ChkRepeatData("Tbl_Incentive", "IncentiveName", TxtIncentiveName.Text) == false)
             {
                 TxtIncentiveName.Clear();
                 TxtIncentiveName.Focus();
             }

         }

         private void TxtIncentiveName_KeyPress(object sender, KeyPressEventArgs e)
         {
            
         }

         private void FlxGrdIncentive_BeforeEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
         {
            
         }
        
      
    }
}
