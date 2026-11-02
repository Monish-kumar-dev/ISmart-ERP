using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class MaterialMapping : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
        DataTable DtAllocate2 = new DataTable();
        public MaterialMapping()
        {
            InitializeComponent();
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
                    if (TxtLocationCode.Text != "")
                    {
                        //if (Convert.ToString(GrdUnitVsPart.CurrentRow.Cells[0].Value) != "")
                        //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Part Code Should Not Be Empty ", SW.strCompanyName);
                        //    return;

                        //}
                    }
                    else
                    {
                        MessageBox.Show("Material Code Should Not Be Empty ", SW.strCompanyName);
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < GrdUnitVsPart.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PartCode"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[0].Value);
                DRow["PartName"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[1].Value);
                DRow["CustomerPartNo"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[2].Value);
                DRow["Uom"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[3].Value);
                DRow["SINo"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.MaterialMap(TxtLocationCode.Text, TxtLocationName.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, textBox3.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                if (MdlAuto.ModuleName == "Purchase")
                {
                    SW.SetFunctionalrights("Purchase", "MaterialMapping");
                }

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdUnitVsPart.Rows.Clear();
                FillGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.MaterialMap1("Fill", TxtLocationCode.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubItemcode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["SubCustomerPartNo"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdOperation);

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MaterialCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lbls1.Visible = true;
                label3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MaterialCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MaterialCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lbls1.Visible = false;
                label3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "MaterialCode":
                        SW.SWComSearch("select distinct a.itemcode,a.itemName,a.CustomerPartNo,a.Uom from tbl_itemhd a where a.MainGroup not in('fg','sa','sf','pa','cp')",
                            "MaterialCode", "a.itemcode", "a.itemName",
                            this, "where", "Material Code", "Material Name", "Asc", "a.CustomerPartNo", "Customer PartNo", "a.Uom", "Uom", "", " ", "", " ", "", "", "", 0, "");
                        break;
                    case "PartCode":
                        //String ItemShape = SW.SWGet_Name("Itemshape", "tbl_itemhd", "itemcode", TxtLocationCode.Text);
                        //SW.SWComSearch("select distinct a.itemcode,a.itemName,a.CustomerPartNo,a.Uom from tbl_itemhd a where a.MainGroup not in('fg','sa','sf','pa','cp') and a.Itemshape='" + ItemShape + "'", "PartCode", "a.itemcode", "a.itemName", this, "where", "Part Code", "Part Name", "Asc", "a.CustomerPartNo", "Customer PartNo", "a.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                        //String ItemShape = SW.SWGet_Name("Itemshape", "tbl_itemhd", "itemcode", TxtLocationCode.Text);
                        SW.SWComSearch("select distinct a.itemcode,a.itemName,a.CustomerPartNo,a.Uom from tbl_itemhd a where a.MainGroup not in('fg','sa','sf','pa','cp')", "PartCode", "a.itemcode", "a.itemName", this, "where", "Part Code", "Part Name", "Asc", "a.CustomerPartNo", "Customer PartNo", "a.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
               
                        break;
                    case "MaterialCode1":
                        SW.SWComSearch("select distinct MaterialCode,CustomerPartNo,SubItemcode,SubCustomerPartNo from Tbl_MaterialMapping where 1=1", "MaterialCode1", "MaterialCode", "CustomerPartNo", this, "where", "Material Code", "Customer PartNo", "Asc", "SubItemcode", "Sub Itemcode", "SubCustomerPartNo", "Sub Customer PartNo", "", "", "", "", "", "", "", 0, "");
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
                    case "MaterialCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        textBox3.Text = FrmView.ListSubVar1;
                        break;
                    case "MaterialCode1":
                        textBox1.Text = FrmView.listvar;
                        textBox2.Text = FrmView.ListSubVar;
                        break;
                    case "PartCode":
                        int RowCount = GrdUnitVsPart.RowCount;
                        if ((GrdUnitVsPart.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            //if (SW.SWGridCheckReapted(GrdUnitVsPart, FrmView.listvar, 0))
                            //{
                                RowCount = GrdUnitVsPart.RowCount;
                                GrdUnitVsPart.Rows.Add();
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                               
                        
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This FG ItemCode already Exist", SW.strCompanyName);
                            //}
                        }
                        else
                        {
                            //if (SW.SWGridCheckReapted(GrdUnitVsPart, FrmView.listvar, 0))
                            //{
                                GrdUnitVsPart.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdUnitVsPart.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdUnitVsPart.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdUnitVsPart.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                               
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This FG ItemCode already Exist", SW.strCompanyName);
                            //}
                        }
                        break;
                
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

         private void BtnCan_Click(object sender, EventArgs e)
         {
             try
             {
                 if (MdlAuto.ModuleName == "Purchase")
                 {
                     SW.SetFunctionalrights("Purchase", "MaterialMapping");
                 }

                 StrAction = "Cancel";
                 if (SW.SWCallSave(this, StrAction))
                 {
                     StrAction = "Cancel";
                     SW.SWFormButtonStatus(this, StrAction);
                     SW.SWCntrlsClear(this);
                     StrAction = "Save";
                     GrdUnitVsPart.Rows.Clear();
                 
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void UnitVsPartMapping_Load(object sender, EventArgs e)
         {
             SW.SWFormColor(this);
             SW.SWLabelColor(this);
             SW.SWGridColor(GrdUnitVsPart);
             SW.SWGridColor(GrdOperation);
             SW.SWRowHeaderNo(GrdUnitVsPart);
             SW.SWRowHeaderNo(GrdOperation);
          
         }

         private void GrdUnitVsPart_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
         {
             if (GrdUnitVsPart.CurrentCell.ColumnIndex == 0)
             {
                 if (TxtLocationCode.Text != "")
                 {
                     Callsearch("PartCode");
                     FrmView FrmV = new FrmView(this, "MatMap");
                     FrmV.Show(this);
                 }
                 else
                 {
                     MessageBox.Show("Material Code Should Not Be Empty ", SW.strCompanyName);
                     return;
                 }
             }
            
         }

         private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (tabControl1.SelectedTab.Text == "Edit")
                 {
                     //SW.SWCntrlsClear(this);
                     //GrdUnitVsPart.Rows.Clear();
                     //StrAction = "Save";
                     FillGrid();
                     StrAction = "Cancel";
                     //if (MdlAuto.ModuleName == "Production")
                     //{
                     //    SW.SetFunctionalrights("Production", "UnitVsPartMapping");
                     //}

                     //SW.SWFormButtonStatus(this, "Cancel");
                    
                 }
                 else
                 {
                     if (StrAction == "Cancel")
                     {
                         SW.SWCntrlsClear(this);
                         GrdUnitVsPart.Rows.Clear();
                         StrAction = "Save";
                         BtnSubmit.Text = "&Submit";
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
         public void DisplayDtTable(string Type, string PartCode)
         {
             try
             {
                 GrdUnitVsPart.Rows.Clear();
                 DataSet DS = new DataSet();
                 DS = BL.MaterialMap1(Type, TxtLocationCode.Text);
                 int row = DS.Tables[0].Rows.Count;
                 if (row > 0)
                 {
                     for (int i = 0; i < row; i++)
                     {
                         GrdUnitVsPart.Rows.Add();
                         GrdUnitVsPart.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SubItemcode"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SubItemName"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SubCustomerPartNo"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                         TxtLocationCode.Text = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                         TxtLocationName.Text = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                         textBox3.Text = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();

                     }
                 }
                 SW.SWRowHeaderNo(GrdUnitVsPart);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
         {

             try
             {
                 if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "")
                 {
                     if (GrdOperation.CurrentCell.ColumnIndex == 4)
                     {
                         //if (MdlAuto.ModuleName == "Production")
                         //{
                         //    SW.SetFunctionalrights("Production", "UnitVsPartMapping");
                         //}

                         //frmFlowProcess_Activated("", e);
                         StrAction = "Update";
                         BtnSubmit.Text = "&Update";
                         TxtLocationCode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                         TxtLocationName.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);
                         DisplayDtTable("SelectDt", TxtLocationCode.Text);
                         tabControl1.SelectedTab = Add;
                         GrdUnitVsPart.Focus();
                         SW.SWFormButtonStatus(this, "Update");

                     }
                     else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                     {
                         //if (MdlAuto.ModuleName == "Production")
                         //{
                         //    SW.SetFunctionalrights("Production", "Flow Process");
                         //}

                         //frmFlowProcess_Activated("", e);


                         if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                         {
                             String StrDeleteErrorResult;
                             DataTable DeleteDtData = new DataTable();
                             DeleteDtData = BL.MaterialMap2("Delete", TxtLocationCode.Text);
                             StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                             if (StrDeleteErrorResult == "547")
                             {
                                 MessageBox.Show("Referance Key Error", SW.strCompanyName);
                             }
                             else if (StrDeleteErrorResult == "No Error")
                             {
                                 MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                 FillGrid();
                                 GrdUnitVsPart.Rows.Clear();
                                 SW.SWCntrlsClear(this);
                                 BtnSubmit.Text = "&Submit";
                                 StrAction = "Save";
                             }
                             else
                             {
                                 MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                             }
                         }


                     }

                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdUnitVsPart_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode == Keys.Enter)
                 {
                     e.SuppressKeyPress = true;
                     SW.SWGridLastColRowGen(GrdUnitVsPart, 0, 13);
                 }
                 if (e.KeyCode == Keys.F1)
                 {
                     if (GrdUnitVsPart.CurrentCell.ColumnIndex == 0)
                     {

                         Callsearch("PartCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
                         FrmV.Show(this);
                       
                     }
                    
                 }
                 else if (e.KeyCode == Keys.F2)
                 {
                     string MatCode = GrdUnitVsPart.Rows[GrdUnitVsPart.CurrentRow.Index].Cells[1].ToString();
                     SW.STRowDelete(GrdUnitVsPart);
                  
                 }
                 else if (e.KeyCode == Keys.F3)
                 {
                     DataGridViewRow DataGrid = new DataGridViewRow();
                     GrdUnitVsPart.Rows.Insert(GrdUnitVsPart.CurrentRow.Index, DataGrid);
                 }
                 SW.SWRowHeaderNo(GrdUnitVsPart);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdUnitVsPart_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                 {
                     if (GrdUnitVsPart.CurrentCell.ColumnIndex == 1)
                     {

                         Callsearch("PartCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
                         FrmV.Show(this);

                     }

                    
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdUnitVsPart_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
         {
             try
             {
                 SW.SWRowHeaderNo(GrdUnitVsPart);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }  
         }

         private void textBox1_Enter(object sender, EventArgs e)
         {
             lblhelp.Visible = true;
         }

         private void textBox1_Leave(object sender, EventArgs e)
         {
             lblhelp.Visible = false;
         }

         private void textBox1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode != Keys.Escape)
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("MaterialCode1");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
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

         private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("MaterialCode1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
                     FrmV.ShowDialog(this);
                     e.Handled = true;
                 }
                 e.Handled = true;
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void textBox1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("MaterialCode1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MatMap");
                 FrmV.ShowDialog(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }

         }

         private void textBox1_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 GrdOperation.Rows.Clear();
                 if (textBox1.Text != "")
                 {
                     DataTable Dt = new DataTable();
                     Dt = BL.MaterialMap2("SelectHd", textBox1.Text);
                     int row = Dt.Rows.Count;
                     if (row > 0)
                     {
                         for (int i = 0; i < row; i++)
                         {
                             GrdOperation.Rows.Add();
                             GrdOperation.Rows[i].Cells[0].Value = Dt.Rows[i]["MaterialCode"].ToString();
                             GrdOperation.Rows[i].Cells[1].Value = Dt.Rows[i]["CustomerPartNo"].ToString();
                             GrdOperation.Rows[i].Cells[2].Value = Dt.Rows[i]["SubItemcode"].ToString();
                             GrdOperation.Rows[i].Cells[3].Value = Dt.Rows[i]["SubCustomerPartNo"].ToString();
                   
                         }
                      
                     }
                     SW.SWRowHeaderNo(GrdOperation);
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
                 textBox1.Clear();
                 textBox2.Clear();
                 FillGrid1();
                 textBox1.Focus();
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }
         }
         private void FillGrid1()
         {
             try
             {
                 GrdOperation.Rows.Clear();
                 DataTable Dt = new DataTable();
                 Dt = BL.MaterialMap2("FillShow", "");
                 if (Dt.Rows.Count > 0)
                 {
                     for (int i = 0; i < Dt.Rows.Count; i++)
                     {
                         GrdOperation.Rows.Add();
                         GrdOperation.Rows[i].Cells[0].Value = Dt.Rows[i]["MaterialCode"].ToString();
                         GrdOperation.Rows[i].Cells[1].Value = Dt.Rows[i]["CustomerPartNo"].ToString();
                         GrdOperation.Rows[i].Cells[2].Value = Dt.Rows[i]["SubItemcode"].ToString();
                         GrdOperation.Rows[i].Cells[3].Value = Dt.Rows[i]["SubCustomerPartNo"].ToString();
                     }
                  }
                 SW.SWRowHeaderNo(GrdOperation);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

       
         
    }
}
