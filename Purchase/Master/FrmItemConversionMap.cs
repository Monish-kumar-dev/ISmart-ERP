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
    public partial class FrmItemConversionMap : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        public FrmItemConversionMap()
        {
            
            InitializeComponent();
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWLabelColor(this);
            new FormBorderizer(this.Controls);
           
            txtMainItemCode.Focus();
            ChkRevision.Checked = false;
            TxtRevisionNo.Visible = false;
            TxtRevisionDate.Visible = false;
            FillGrid("Fill");
            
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
        

        private void FrmVendorItemMap_Load(object sender, EventArgs e)
        {
            GridFItemmat.Rows.Count = 1;
            GridFItemmat.Rows.Count = 2;
            SW.SWRowHeaderNocomp(GridFItemmat);
            SW.SWRowHeaderNocomp(GrdItemMap);
            GrdItemMap.Rows.Count = 1;
            GrdItemMap.Rows.Count = 2; 
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Purchase", "Item Conversion");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            CmbPageSize.SelectedIndex = 0;
            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
          //  FillGrid("Fill");
            TxtPageNo.Text = "1";
            txtMainItemCode.Focus();
            ChkRevision.Visible=false;
            GrpRev.Visible = false;
            GrdItemMap.Cols[3].Editor = this.textBox1;

             
        }

        #region Pagination
        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectItemConvMapping("", 0, "Show", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

     

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
              
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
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
        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GridFItemmat.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GridFItemmat.Rows.Count > 1)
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

     

        
        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

      

        #endregion

        private void FillGrid(string Event)
        {
            SW.ApplicationLog("1/Item Conversion Mapping/FillGrid/15");


            GridFItemmat.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SelectItemConvMapping("", 0, "FillGrid", "", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "TextChanged")
            {
                dt = BL.SelectItemConvMapping(TxtSSupplierCode.Text, 0, "Select","","","");
            }
            else if (Event == "Show")
            {
                dt = BL.SelectItemConvMapping("", 0, "Show", "","","");
            }

            FillData(dt);
          
            SW.ApplicationLog("1/Item Conversion Mapping/FillGrid/16");
        }


        private void FillData(DataTable dt)
        {

            GridFItemmat.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridFItemmat.Rows.Add();
                    GridFItemmat[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    GridFItemmat[i + 1, 1] = dt.Rows[i]["MainItemCode"].ToString();
                    GridFItemmat[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["MainItemCode"].ToString());
                    GridFItemmat[i + 1, 3] = SW.SWGet_MaxName("RevisionNo", "Tbl_ItemConversionMapRev", "MainItemCode", dt.Rows[i]["MainItemCode"].ToString());
                }
               
            }
        }


        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string Type)
        {
            SW.ApplicationLog("1/Item Conversion Mapping/InsertTable/15");
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("MainItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainItemUom", typeof(String)));
            DtData.Columns.Add(new DataColumn("SubItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Norms", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevisionFlag", typeof(int)));
            DtData.Columns.Add(new DataColumn("RevisionNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("RevisionDate", typeof(String)));


            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < GrdItemMap.Rows.Count ; i++)
            {
                DRow = DtData.NewRow();
                DRow["MainItemCode"] = txtMainItemCode.Text;
                DRow["MainItemUom"] = txtMainUom.Text;
                DRow["SubItemCode"] = Convert.ToString(GrdItemMap[i, 1]);
                DRow["Norms"] = Convert.ToString(GrdItemMap[i, 3]);
                DRow["UOM"] = Convert.ToString(GrdItemMap[i, 4]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DRow["RevisionDate"] = TxtRevisionDate.Text;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

           
            int flag = 0;
            if (ChkRevision.Checked == true)
            {
                flag = 1;
            }
            else
            {
                flag = 0;
            }

          

            DtInsert = BL.ItemConversionMapping(txtMainItemCode.Text, txtMainUom.Text,flag, Type, DtAllocate,MdlAuto.StrUserName);


            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Item Conversion");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                txtMainItemCode.Focus();
                ChkRevision.Checked = false;
                TxtRevisionNo.Visible = false;
                TxtRevisionDate.Visible = false;
                GrdItemMap.Rows.Count = 1;
                GrdItemMap.Rows.Count = 2;
                GrpRev.Visible = false;
                FillGrid("Fill");
              //  GrdItemMap.Rows.Add();
                c1NumericEdit1.Value = 0.00;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
            SW.ApplicationLog("1/Item Conversion Mapping/InsertTable/16");
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                SW.ApplicationLog("1/Item Conversion Mapping/Callsearch/15"); 
                switch (_strOpt)
                {
                    case "ItemConversionMapping":
                      
                        SW.SWComSearch("PurchaseCallSearch", "ITEMCONVERSIONMAP", "ItemConversionMapping", "", "", "", "", "", "", "", "", "");
                        
                        break;
                    case "MainItemCode":
                  
                        SW.SWComSearch("PurchaseCallSearch", "ITEMCONVERSIONMAPMAINITEMCODE", "MainItemCode", "", "", "", "", "", "", "", "", "");
                      ;
                        break;
                    case "SubItemCode":
                       
                        SW.SWComSearch("PurchaseCallSearch", "ITEMCONVERSIONMAPSUBITEMCODE", "SubItemCode", "", "", "", "", "", "", "", "", "");
                  
                        break;
                    case "Uom":
                       
                        SW.SWComSearch("PurchaseCallSearch", "ITEMCONVERSIONMAPUOM", "Uom", "", "", "", "", "", "", "", "", "");
                       
                        break;
                
                }
                SW.ApplicationLog("1/Item Conversion Mapping/Callsearch/16"); 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                SW.ApplicationLog("1/Item Conversion Mapping/ShowRecords/15"); 
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "ItemConversionMapping":
                        TxtSSupplierCode .Text = FrmViewNew.listvar;
                        break;

                    case "MainItemCode":
                        txtMainItemCode .Text = FrmViewNew.listvar;
                        txtMainItemName .Text = FrmViewNew.ListSubVar;
                        txtMainUom.Text = FrmViewNew.ListSubVar1;
                        txtNorms.Text = "1";
                        GrdItemMap.Focus();
                        break;

                    case "SubItemCode":
                         int CurRow = GrdItemMap.RowSel;
                 
                           if (SW.SWFlexGridCheckReapted(GrdItemMap, FrmViewNew.listvar,1))
                            {

                               GrdItemMap[CurRow, 1] = FrmViewNew.listvar;
                                GrdItemMap[CurRow, 2] = FrmViewNew.ListSubVar;
                                GrdItemMap[CurRow, 4] = FrmViewNew.ListSubVar1;
                                GrdItemMap.Col = 3;
                                SW.SWRowHeaderNocomp(GrdItemMap);                              
                            }
                            else
                            {
                                MessageBox.Show( "This Item Already Exist", SW.strCompanyName);
                            }
                        break;    
               
                    case "Uom":
                      int  CurRowhh = GrdItemMap.Row;
                       GrdItemMap[CurRowhh, 4] = FrmViewNew.listvar;
                       GrdItemMap.Col = 3;
                         break;
                               
                }
                SW.ApplicationLog("1/Item Conversion Mapping/ShowRecords/16"); 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMainItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtMainItemCode_DoubleClick(object sender, EventArgs e)
        {
          
          if (StrAction == "Save")
           {
               Callsearch("MainItemCode");
               SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
               FrmV.ShowDialog(this);
           }
          
        }
        
        public void DisplayDt(String SupplierCode)
        {
            SW.ApplicationLog("1/Item Conversion Mapping/DisplayDt/15"); 
                txtNorms.Text = "1";
                DataTable DT = new DataTable();
                DT = BL.SelectItemConvMapping(SupplierCode,0,"SelectDt","","","");
              GrdItemMap.Rows.Count=1;
              if (DT.Rows.Count > 0)
            {
                txtMainUom.Text = DT.Rows[0]["MainItemUom"].ToString();
                for (int i = 0; i < DT.Rows.Count ; i++)
                {
                         GrdItemMap.Rows.Add();
                         GrdItemMap[i+1, 1] = DT.Rows[i]["SubItemCode"].ToString();
                        
                         GrdItemMap[i+1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["SubItemCode"].ToString());
                         GrdItemMap[i+1, 3] = DT.Rows[i]["Norms"].ToString();
                         GrdItemMap[i+1, 4] = DT.Rows[i]["UOM"].ToString();

           
                    }
                SW.SWRowHeaderNocomp(GrdItemMap);
                }
              SW.ApplicationLog("1/Item Conversion Mapping/DisplayDt/16"); 
           
        }

       
   
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
           
         e.Handled = true;
            
        }

        private void txtMainItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
          
        }

        private void txtMainItemCode_Enter(object sender, EventArgs e)
        {
          
                if (StrAction == "Save")
                {
                    SW.VisibleF1Hlp(lbls1, LblHelp, 0);
                }
           
        }

        private void txtMainItemCode_Leave(object sender, EventArgs e)
        {
           
                LblHelp.Visible = false;
           
        }

      

        private void FrmVendorItemMap_KeyPress(object sender, KeyPressEventArgs e)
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
            
        private void FrmVendorItemMap_FormClosing(object sender, FormClosingEventArgs e)
        {
          
      
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "Item Conversion");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
           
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

  
        private void Save()
         
        {

            if (txtMainItemCode.Text == "")
                {
                    MessageBox.Show("MainItem Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtMainItemCode.Focus();
                }

                else
                {
                    if ((SW.ValidateForm(this))  && (SW.SWFlxGridValidate(GrdItemMap)))
                    {

                        if (ChkRevision.Checked == false)
                        {
                            //if (SW.ChkReverseData("This Item", "SupGrnDt", "ItemCode", txtMainItemCode.Text, "", "", "Goods Receipt Note(Supplier)") == true)
                            //{
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }

                            //}
                            //else
                            //{
                            //    return;
                            //}

                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
                    SW.SetFunctionalrights("Purchase", "Item Conversion");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                 
                    SW.SWCntrlsClear(this); 
                   GrdItemMap.Rows.Count = 1;
                   StrAction = "Save";
                    ChkRevision.Checked = false;
                    TxtRevisionNo.Visible = false;
                    TxtRevisionDate.Visible = false;
                    txtMainItemCode.Focus();
                    GrpRev.Visible = false;
                    GrdItemMap.Rows.Add();
                    c1NumericEdit1.Value = 0.00;
                    
                }
           
        }

        private void FrmVendorItemMap_Activated(object sender, EventArgs e)
        {
            
                 MdlAuto.StrDelete = "1";
                  MdlAuto.StrUpate = "1";
                
            
           
        }

        private void TxtSSupplierCode_DoubleClick(object sender, EventArgs e)
        {
          
                Callsearch("ItemConversionMapping");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                FrmV.ShowDialog(this);
            
           
        }

        private void TxtSSupplierCode_Enter(object sender, EventArgs e)
        {
           
                LblHelp2.Visible = true;
           
        }

        private void TxtSSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemConversionMapping");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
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

        private void TxtSSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
             if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemConversionMapping");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
           
        

        private void TxtSSupplierCode_Leave(object sender, EventArgs e)
        {
          
                LblHelp2.Visible = false;
           
        }

        private void TxtSSupplierCode_TextChanged(object sender, EventArgs e)
        {
        
           
           
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
           
                TxtSSupplierCode.Clear();
                FillGrid("Show");
                TxtSSupplierCode.Focus();
            
                     
        }

       

      

        private void TbCtrlSuppMatMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSuppMatMap.SelectedTab.Text == "Add")
            {
                if (StrAction == "Update")
                {
                    GrpRev.Visible = true;

                }
            }           
             if (TbCtrlSuppMatMap.SelectedTab.Text == "Edit")
                {
                    FillGrid("Fill");
                    if (Convert.ToDouble(GridFItemmat.Rows.Count) > 1)
                    {
                        TxtSSupplierCode.Clear();
                        TxtPageNo.ReadOnly = false;
                        
                        GridFItemmat.Rows.Count = 1;
                        GridFItemmat.Rows.Count = 2;
                        SW.SWRowHeaderNocomp(GridFItemmat);
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        FillGrid("Fill");
                    }
                    else
                    {
                        GridFItemmat.Rows.Count = 1;
                        GridFItemmat.Rows.Count = 2;
                        SW.SWRowHeaderNocomp(GridFItemmat);
                       
                        TxtPageNo.ReadOnly = true;
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        FillGrid("Fill");
                    }                                
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWRowHeaderNocomp(GridFItemmat);
                        GridFItemmat.Rows.Count = 2;
                        GrdItemMap.Rows.Count = 1;
                        SW.SWCntrlsClear(this); 
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdItemMap.Rows.Add();
                    }
                }  
        }

      

        private void ChkRevision_CheckedChanged(object sender, EventArgs e)
        {
            SW.ApplicationLog("1/Item Conversion Mapping/ChkRevision_CheckedChanged/15");

            Stringcheck();
                if (StrAction == "Update")
                {

                    if (ChkRevision.Checked == true)
                    {
                        LblRevisionNo.Visible = true;
                        TxtRevisionNo.Visible = true;
                        TxtRevisionDate.Visible = true;
                        int count = 0;
                        DataTable dt = new DataTable();
                        dt = BL.SelectItemConvMapping(txtMainItemCode.Text,0,"RevisionNo","","","");
                        if (dt.Rows[0]["RevisionNo"] == DBNull.Value)
                        {
                            count = 1;
                        }
                        else
                        {
                            count = Convert.ToInt32(dt.Rows[0]["RevisionNo"].ToString());
                            count += 1;
                        }
                        TxtRevisionNo.Text = count.ToString();
                        TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        LblRevisionNo.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        TxtRevisionNo.Clear();
                        TxtRevisionDate.Clear();
                    }
                }
                SW.ApplicationLog("1/Item Conversion Mapping/ChkRevision_CheckedChanged/16");            
        }

        //private void GrdItemMap_DoubleClick(object sender, EventArgs e)
        //{
        //    if (txtMainItemCode.Text!= "")
        //    {
        //        if (GrdItemMap.ColSel == 1)
        //        {
        //            Callsearch("SubItemCode");
        //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
        //            FrmV.ShowDialog(this);
        //        }
        //        if (GrdItemMap.ColSel == 4)
        //        {
        //             Callsearch("Uom");
        //             SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
        //             FrmV.ShowDialog(this);
                        
                    
        //        }
        //    }
        //}

        private void GrdItemMap_Enter(object sender, EventArgs e)
        {
            if (GrdItemMap.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            //LblRowIns.Visible = true;
            if (GrdItemMap.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            LblRowIns.Visible = true;
        }

        private void GrdItemMap_KeyDown(object sender, KeyEventArgs e)
        {
           
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (GrdItemMap.ColSel == 1)
                        {
                        Callsearch("SubItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                        FrmV.ShowDialog(this);
                        }

                        else if (GrdItemMap.ColSel == 4)
                       {
                        Callsearch("Uom");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                        FrmV.ShowDialog(this);
                        }
                    else
                    {
                        e.SuppressKeyPress = false;
                        //e.Handled = true;
                    }
                }
                    
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdItemMap);
                SW.SWRowHeaderNocomp(GrdItemMap);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdItemMap);
                SW.SWRowHeaderNocomp(GrdItemMap);

            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemMap, GrdItemMap.Cols.Count, 13);
            }

        }

        private void GrdItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdItemMap.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SubItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                    FrmV.ShowDialog(this);
                }
            }
            if (GrdItemMap.ColSel == 4)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Uom");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void GrdItemMap_Leave(object sender, EventArgs e)
        {
            if (GrdItemMap.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            LblRowIns.Visible = false;
            if (GrdItemMap.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
        }

        private void GridFItemmat_Click(object sender, EventArgs e)
        {
            if (GridFItemmat.MouseRow > 0)
            {
                int selectedRow = GridFItemmat.Row;
                if (selectedRow >= 1)
                {
                    if (Convert.ToString(GridFItemmat[selectedRow, 1]) != "")
                    {
                        FrmVendorItemMap_Activated("", e);
                        if (GridFItemmat.ColSel == 4)
                        {
                            SW.ApplicationLog("1/Item Conversion Mapping/Update/15");
                            SW.SetFunctionalrights("Purchase", "Item Conversion");
                            StrAction = "Update";
                            ChkRevision.Visible = true;
                            txtNorms.Text = "1";
                            txtMainItemCode.Text = Convert.ToString(GridFItemmat[selectedRow, 1]);
                            txtMainItemName.Text = Convert.ToString(GridFItemmat[selectedRow, 2]);
                            DisplayDt(Convert.ToString(GridFItemmat[selectedRow, 1]));
                            SW.SWFormButtonStatus(this, "Update");
                            txtMainItemCode.Focus();
                            TbCtrlSuppMatMap.SelectedTab = Add;
                            GridFItemmat.Col = 1;
                            SW.ApplicationLog("1/Item Conversion Mapping/Update/16");
                        }
                        else if (GridFItemmat.ColSel == 5)
                        {
                            SW.ApplicationLog("1/Item Conversion Mapping/Delete/15");
                            SW.SetFunctionalrights("Purchase", "Item Conversion");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            GridFItemmat.Col = 1;
                            //if (SW.ChkReverseData("This Item", "SupGrnDt", "ItemCode", Convert.ToString(GridFItemmat[selectedRow, 1]), "", "", "Goods Receipt Note(Supplier)")==true)
                            //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectItemConvMapping(Convert.ToString(GridFItemmat[selectedRow, 1]), Convert.ToInt16(GridFItemmat[selectedRow, 3]), "Delete", MdlAuto.StrUserName, "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSSupplierCode.Clear();
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    txtMainItemCode.Focus();
                                    GrdItemMap.Rows.Count = 1;
                                    CmbPageSize.SelectedIndex = 0;
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    FillGrid("Fill");
                                    TxtPageNo.Text = "1";
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                if (GridFItemmat.Rows.Count > 1)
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
                            }
                        }
                    }
                    SW.ApplicationLog("1/Item Conversion Mapping/Delete/16");
                }
            }

        }

        private void GrdItemMap_Click(object sender, EventArgs e)
        {

        }

        private void LblHelp_Click(object sender, EventArgs e)
        {

        }

        private void txtMainItemCode_Enter_1(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void txtMainItemCode_Leave_1(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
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

            FillGrid("Fill");
            TxtPageNo_Validated("", e);
            TxtSSupplierCode.Clear();
            TxtSSupplierCode.Focus();
        }

        private void GrdItemMap_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (GrdItemMap.MouseRow != 0 && GrdItemMap.MouseCol != 0)
            {
                if (txtMainItemCode.Text != "")
                {
                    if (GrdItemMap.ColSel == 1)
                    {
                        Callsearch("SubItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                        FrmV.ShowDialog(this);
                    }
                    if (GrdItemMap.ColSel == 4)
                    {
                        Callsearch("Uom");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ItemConversionMapping");
                        FrmV.ShowDialog(this);


                    }
                }
            }
       }

        private void GrdItemMap_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            GrdItemMap.Cols[3].Editor = this.textBox1;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (TxtSSupplierCode.Text != "")
            {
                FillGrid("TextChanged");
            }
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GrdItemMap.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdItemMap[i + 1, 3]) == "")
                {
                    GrdItemMap[i + 1, 3] = "0.00";
                }
               

            }
        }

        private void GrdItemMap_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }
       
    }
}
