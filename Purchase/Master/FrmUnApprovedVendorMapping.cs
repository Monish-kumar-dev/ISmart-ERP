using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Reflection;
using System.Resources;
using System.Data.SqlClient;
using System.Configuration;
using C1.Win.C1FlexGrid;



namespace SWOT_MFG
{
    public partial class FrmUnApprovedVendorMapping : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        String StrAction, ErrorResult;
        string MainCode1 = "";
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;

        public FrmUnApprovedVendorMapping(string Vendor = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            SW.SWLabelColor(this);

        }

        private void FrmUnApprovedVendorMapping_Load(object sender, EventArgs e)
        {
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            SW.SWRowHeaderNocomp(GrdSSuppMap);
            SW.SWRowHeaderNocomp(Grdvendordetails);
            // GrdflxSuppPrice.Rows.Count = 2;
            SW.SetFunctionalrights("Purchase", " UnApproved Vendor Mapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtVendorCode.Focus();
            //LblS3.Visible = false;
            LblHelp.Visible = true;
            CmbPageSize.SelectedIndex = 0;
            TxtPageNo.Text = "1";
           // this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            //  FillGrid1();
            //TxtSupCode.Focus();
            LblHelp1.Visible = true;
            LblRowIns.Visible = true;
            LblDelRow.Visible = true;     
        }
        public void Callsearch(string _strOpt)
        {
            SW.ApplicationLog("1/UnApproved Vendor Mapping/Callsearch/15");
            switch (_strOpt)
            {
                case "vendor":
                    SW.SWComSearch("PurchaseCallSearch", "VENDORMASTERVENDOR", "vendor", "", "", "", "", "", "", "", "", "");
                    break;
                case "Supplier":
                    SW.SWComSearch("PurchaseCallSearch", "VENDORAPPROVAL", "Supplier", "", "", "", "", "", "", "", "", "");
                    break;
                case "Group":
                    SW.SWComSearch("PurchaseCallSearch", "VENDORGROUPAPPROVAL", "Group", TxtVendorCode.Text, "", "", "", "", "", "", "", "");
                    break;
            }
            SW.ApplicationLog("1/UnApproved Vendor Mapping/Callsearch/16");
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            SW.ApplicationLog("1/Vendor Vs Item Mapping/ShowRecords/15");
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "vendor":
                    TxtVendorCode.Text = FrmViewNew.listvar;
                    TxtPartyName.Text = FrmViewNew.ListSubVar;
                  
                    break;

                case "Supplier":
                    TxtCode.Text = FrmViewNew.listvar;
                    break;

                case "Group":
                    int CurRow = Grdvendordetails.RowSel;
                    
                         if (SW.SWFlexGridCheckReapted(Grdvendordetails, FrmViewNew.listvar, 1))
                    {
                        Grdvendordetails[CurRow, 1] = FrmViewNew.listvar;
                        Grdvendordetails[CurRow, 2] = FrmViewNew.ListSubVar;
                             }
                    else
                    {
                        MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                    }
                         SW.SWRowHeaderNocomp(Grdvendordetails);
                                          
                    break;
         
            }
           
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UnApproval");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (StrAction == "Save")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("vendor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UnApproval");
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

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtVendorCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtVendorCode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                LblHelp.Visible = true;
            }
        }

        private void Grdvendordetails_DoubleClick(object sender, EventArgs e)
        {
            if (Grdvendordetails.Rows.Fixed == 1)
            {
                if (Grdvendordetails.ColSel == 1)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UnApproval");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void Grdvendordetails_Enter(object sender, EventArgs e)
        {
            if (Grdvendordetails.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = false;
            }
            if (Grdvendordetails.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            LblRowIns.Visible = true;
        }

        private void Grdvendordetails_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void Grdvendordetails_KeyDown(object sender, KeyEventArgs e)
        {
            if (Grdvendordetails.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UnApproval");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        //e.SuppressKeyPress = false;
                        //e.Handled = true;
                    }
                }
                // e.Handled = true;
            }


            if (e.KeyCode == Keys.F2)
            {
                if (Grdvendordetails.Rows.Count > 1)
                {
                    SW.C1RowDelete(Grdvendordetails);
                    SW.SWRowHeaderNocomp(Grdvendordetails);
                }
            }
            //if (GrdflxSuppPrice.ColSel == 8)
            //{
            //    if (e.KeyCode == Keys.Delete)
            //    {
            //        int Row = GrdflxSuppPrice.RowSel;
            //        int Col = GrdflxSuppPrice.ColSel;

            //        GrdflxSuppPrice.Clear(ClearFlags.Content, Row, Col);

            //    }
            //}


            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(Grdvendordetails);
                SW.SWRowHeaderNocomp(Grdvendordetails);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(Grdvendordetails, Grdvendordetails.Cols.Count, 13);
            }
           
        }

        private void Grdvendordetails_Leave(object sender, EventArgs e)
        {
            if (Grdvendordetails.ColSel == 1)
            {
                LblHelp1.Visible = true;
            }
            else
            {
                LblHelp1.Visible = false;
            }
            LblRowIns.Visible = false;
            if (Grdvendordetails.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }

            else
            {
                LblDelRow.Visible = false;
            }
        }

       

        private void TxtCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UnApproval");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtCode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                label1.Visible = true;
            }
        }

        private void TxtCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (StrAction == "Save")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "UnApproval");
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

        private void TxtCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCode_Leave(object sender, EventArgs e)
        {
            label1.Visible = true;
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
            //SW.ApplicationLog("1/Vendor Vs Item Mapping/InsertTable/15");
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
              string com = TxtVendorCode.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("VendorCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("VendorCode1", typeof(String)));
            DtData.Columns.Add(new DataColumn("VendorName1", typeof(String)));


            for (int i = 0; i < Grdvendordetails.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["VendorCode"] = Convert.ToString(com);
                DRow["VendorCode1"] = Convert.ToString(Grdvendordetails[i + 1, 1]);
                DRow["VendorName1"] = Convert.ToString(Grdvendordetails[i + 1, 2]);



                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

          

                DtInsert = BL.Insertvendor(TxtVendorCode.Text,TxtPartyName.Text,MdlAuto.StrAccYear, DtAllocate,Type);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show(TxtVendorCode.Text + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Grdvendordetails.Rows.Count = 1;
                    SW.SWCntrlsClear(this);                  
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtVendorCode.Focus();
                    LblHelp.Visible = true;
                    FillGrid1();
                    Grdvendordetails.Rows.Count = 2;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
        private void FillGrid1()
        {
          

            GrdSSuppMap.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectVendor("", "FillGrid", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {

                    GrdSSuppMap.Rows.Add();
                    GrdSSuppMap[i + 1, 1] = dt.Rows[i]["VendorCode"].ToString();
                    GrdSSuppMap[i + 1, 2] = dt.Rows[i]["VendorName"].ToString();
                    
                }
            }
            SW.SWRowHeaderNocomp(GrdSSuppMap);           
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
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
                    if (SW.SWFlxGridValidate(Grdvendordetails))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }

        }

        private void button2_Click(object sender, EventArgs e)
        {
            GrdSSuppMap.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.SelectVendor(TxtCode.Text, "text", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSSuppMap.Rows.Add();
                    GrdSSuppMap[i + 1, 1] = dt.Rows[i]["VendorCode"].ToString();
                    GrdSSuppMap[i + 1, 2] = dt.Rows[i]["VendorName"].ToString();
                    //GrdItemDetails[i + 1, 3] = dt.Rows[i]["ItemName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdSSuppMap);

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtCode.Clear();         
            FillGrid1();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
           
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                Grdvendordetails.Rows.Count = 1;
                Grdvendordetails.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtVendorCode.Focus();
              
                LblHelp.Visible = true;
                LblHelp1.Visible = true;
               
            }
        }

        private void TbCtrlSuppMatMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlSuppMatMap.SelectedTab.Text == "Edit")
            {

                FillGrid1();
                if (Convert.ToDouble(GrdSSuppMap.Rows.Count) > 1)
                {
                    TxtPageNo.ReadOnly = false; ;
                    CmbPageSize.SelectedIndex = 0;
                    //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid1();
                    TxtPageNo.Text = "1";
                    LblHelp.Visible = true;
                    LblHelp1.Visible = true;
                    TxtCode.Focus();
                    //WaterMark();
                    if (GrdSSuppMap.Rows.Count > 1)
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
                else
                {
                    LblHelp.Visible = true;
                    //FillGrid();
                    TxtPageNo.ReadOnly = true;
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid1();
                    LblHelp1.Visible = true;
                    //TxtSSupplierCode.Focus();
                    //WaterMark();
                }

            }
            else
            {
                LblRowIns.Visible = true;
                LblDelRow.Visible = true;
                if (StrAction == "Cancel")
                {
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    LblHelp.Visible = true;
                    LblHelp1.Visible = true;
                }
            }
        }

        private void GrdSSuppMap_Click(object sender, EventArgs e)
        {

        }
        public void DisplayDt(String SupplierCode)
        {
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/DisplayDt/15");
            DataTable DT = new DataTable();
            DT = BL.SelectVendor(SupplierCode, "SelectDt","","");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                Grdvendordetails.Rows.Count = 1;
                for (int i = 0; i < row; i++)
                {
                    Grdvendordetails.Rows.Add();
                    Grdvendordetails[i + 1, 1] = DT.Rows[i]["VendorCode1"].ToString();
                    Grdvendordetails[i + 1, 2] = DT.Rows[i]["VendorName1"].ToString();
                  
                }
            }
            SW.SWRowHeaderNocomp(Grdvendordetails);
            
        }

        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSSuppMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdSSuppMap.MouseRow > 0)
            {
                int selectedRow = GrdSSuppMap.Row;
                if (selectedRow != -2)
                {
                    if (Convert.ToString(GrdSSuppMap[selectedRow, 1]) != "")
                    {
                        //W.ApplicationLog("1/UnApproved Vendor Mappingg/GrdSSuppMap_Click/update/15");
                        //FrmVendorItemMap_Activated("", e);
                        if (GrdSSuppMap.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Purchase", "UnApproved Vendor Mapping");
                            StrAction = "Update";
                            TxtVendorCode.Text = Convert.ToString(GrdSSuppMap[selectedRow, 1]);
                            TxtPartyName.Text = Convert.ToString(GrdSSuppMap[selectedRow, 2]);
                            DisplayDt(Convert.ToString(GrdSSuppMap[selectedRow, 1]));
                          
                            SW.SWFormButtonStatus(this, "Update");
                            TxtVendorCode.Focus();
                            TbCtrlSuppMatMap.SelectedTab = Add;
                            GrdSSuppMap.Col = 1;
                            //SW.ApplicationLog("1/Vendor Vs Item Mapping/GrdSSuppMap_Click/update/16");
                        }
                        else if (GrdSSuppMap.ColSel == 4)
                        {

                            SW.SetFunctionalrights("Purchase", "UnApproved Vendor Mapping");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                          
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            if (StrAction != "Update")
                                            {
                                            }
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            Grdvendordetails.Rows.Count = 1;
                                            TxtVendorCode.Focus();
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.SelectVendor(Convert.ToString(GrdSSuppMap[selectedRow, 1]), "Delete","","");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtCode.Clear();
                                                // GrdflxSuppPrice.Rows.Count = 2;
                                                FillGrid1();
                                                CmbPageSize.SelectedIndex = 0;
                                               // this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                                FillGrid1();
                                                if (GrdSSuppMap.Rows.Count > 1)
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = true;

                                                }


                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }
                                        }
                                        //SW.ApplicationLog("1/Vendor Vs Item Mapping/GrdSSuppMap_Click/Delete/16");
                                    }
                                }
                            }
                        }
                    }
                }
}
        

       