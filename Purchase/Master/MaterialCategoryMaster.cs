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
    public partial class MaterialCategoryMaster : Form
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

        public MaterialCategoryMaster()
        {
            InitializeComponent();
            SW.SWFormColor(this);
            StrAction = "Save";
           // SW.SWFormButtonStatus(this, "Save");
            TxtItemCategory.Focus();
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
            if (SW.ValidateForm(this) )
            {

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                    
                }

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
            
            dt.Rows.Clear();

            dt = BL.MaterialCategoryMaster(TxtItemCategory.Text, TxtMaterialType.Text,cmbTallyCategory.Text, MdlAuto.StrUserName, SW.SWDateNow(),Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                cmbTallyCategory.SelectedIndex = -1;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                FillGrid1();
                TxtItemCategory.Focus();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
            
        }
        private void FillGrid1()
        {
            SW.ApplicationLog("1/MainGroupMaster/FillGrid/15");
            //GrdMainCategory.DataSource = null;
            //GrdMainCategory.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            dt = BL.SelectMaterialCategoryMaster("", "FillGrid1", "");
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdMainCategory.Rows.Add();
                //    GrdMainCategory[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    GrdMainCategory[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
                //    GrdMainCategory[i + 1, 2] = dt.Rows[i]["MainGroupName"].ToString();

                //}
                GrdMainCategory.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdMainCategory);
            }
            else
            {
                GrdMainCategory.DataSource = dt;
                GrdMainCategory.Refresh();
            }
        }
        private void MaterialCategoryMaster_Load(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void TxtItemCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CategoryMaster1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true; 
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtMaterialType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CategoryMaster2");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
            e.KeyChar = Char.ToUpper(e.KeyChar); 
            
        }

        private void TxtItemCategory_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                TxtItemCategory.ReadOnly = true;
            }
            else
            {
                TxtItemCategory.ReadOnly = false;
            }
        }

        private void TxtItemCategory_Click(object sender, EventArgs e)
        {
            if (StrAction == "Update")
            {
                TxtItemCategory.ReadOnly = true;
            }  
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
               // SW.SetFunctionalrights("Purchase", "Main Group");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                cmbTallyCategory.SelectedIndex = -1;
                StrAction = "Save";
                TxtItemCategory.Focus();
                FillGrid("Fill");
            } 
        }
         private void FillGrid(string Event)
        {
            
            //GrdMainCategory.DataSource = null;
            //GrdMainCategory.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();
            if (Event == "Fill")
            {
                dt = BL.SelectMaterialCategoryMaster("", "FillGrid", "");
            }
            else if (Event == "Show")
            {
                dt = BL.SelectMaterialCategoryMaster("", "FillGrid", "");
            }
            else
            {
                dt = BL.SelectMaterialCategoryMaster(TxtSMainGroupCode.Text, "TextChanged", "");
            }
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    GrdMainCategory.Rows.Add();
                      
                //    GrdMainCategory[i + 1, 1] = dt.Rows[i]["MainGroupCode"].ToString();
                //    GrdMainCategory[i + 1, 2]= dt.Rows[i]["MainGroupName"].ToString();

                //}
                GrdMainCategory.DataSource = dt;
                SW.SWRowHeaderNocomp(GrdMainCategory);
            }
            if (dt.Rows.Count == 0)
            {
                GrdMainCategory.DataSource = dt;
                GrdMainCategory.Refresh();
            }
           

        }

        private void GrdMainCategory_MouseDoubleClick(object sender, MouseEventArgs e)
         {
             
         }

        private void button2_Click(object sender, EventArgs e)
        {
          FillGrid("TextChange");
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
             SW.SWCntrlsClear(this);
            TxtItemCategory.Clear();
            TxtMaterialType.Clear();
            cmbTallyCategory.SelectedIndex=-1;
            BtnSubmit.Text = "&Submit";
            StrAction = "Save";
            FillGrid("Show");
            
            
            
        }

        private void TxtSMainGroupCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CategoryMaster");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtSMainGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CategoryMaster");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "CategoryMaster":
                    SW.SWComSearch("PurchaseCallSearch", "MAINGROUPMASTERCATEGORY", "CategoryMaster", "", "", "", "", "", "", "", "", "");
                    break;
                case "CategoryMaster1":
                    SW.SWComSearch("PurchaseCallSearch", "MAINGROUPMASTERCATEGORYCODE", "CategoryMaster1", "", "", "", "", "", "", "", "", "");
                    break;
                case "CategoryMaster2":
                    SW.SWComSearch("PurchaseCallSearch", "MAINGROUPMASTERCATEGORYCDE", "CategoryMaster2", "", "", "", "", "", "", "", "", "");
                    break;

            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CategoryMaster":
                    TxtSMainGroupCode.Text = FrmViewNew.listvar;
                    TxtSMainGroupName.Text = FrmViewNew.ListSubVar;
                    break;
                case "CategoryMaster1":
                    //TxtSMainGroupCode.Text = FrmViewNew.listvar;
                    TxtItemCategory.Text = FrmViewNew.ListSubVar;
                    break;
                case "CategoryMaster2":
                    //TxtSMainGroupCode.Text = FrmViewNew.listvar;
                    TxtMaterialType.Text = FrmViewNew.ListSubVar;
                    break;
            }
           
        }

        private void GrdMainCategory_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdMainCategory.MouseRow > 0)
            {
                int selectedRow = GrdMainCategory.Row;

                if (GrdMainCategory.ColSel == 4)
                {

                    StrAction = "Update";
                    TxtItemCategory.Text = Convert.ToString(GrdMainCategory[selectedRow, 1]);
                    TxtMaterialType.Text = Convert.ToString(GrdMainCategory[selectedRow, 2]);
                    cmbTallyCategory.Text = Convert.ToString(GrdMainCategory[selectedRow, 3]);
                    SW.SWFormButtonStatus(this, "Update");

                }


                else if (GrdMainCategory.ColSel == 5)
                {

                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allowed", CompanyName);
                        return;
                    }

                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        GrdMainCategory.Col = 1;
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.SelectMaterialCategoryMaster(Convert.ToString(GrdMainCategory[selectedRow, 1]), "Delete", MdlAuto.StrUserName);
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
                        SW.SWCntrlsClear(this);
                        cmbTallyCategory.SelectedIndex = -1;
                        FillGrid("Fill");

                    }

                }

            }
        }

        private void TxtItemCategory_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("CategoryMaster1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtItemCategory_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CategoryMaster1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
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

        private void TxtMaterialType_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CategoryMaster2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
            FrmV.ShowDialog(this);
        }

        private void TxtMaterialType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CategoryMaster2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainMaterialCategoryMaster");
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
            }
       

        }
    

