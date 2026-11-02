using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmRMMapping : Form
    {
        
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmRMMapping()
        {
            InitializeComponent();
        }
        private void Header()
        {
            GrdRmMap.Rows.Count = 3;
            GrdRmMap.Rows.Fixed = 2;
            GrdRmMap.Cols.Count = 20;

            GrdRmMap[0, 0] = "SI NO";
            GrdRmMap[1, 0] = "SI NO";

            GrdRmMap[0, 1] = "BLANK";
            GrdRmMap[1, 1] = "Item Code";
            GrdRmMap[0, 2] = "BLANK";
            GrdRmMap[1, 2] = "Item Name";
            GrdRmMap[0, 3] = "BLANK";
            GrdRmMap[1, 3] = "Length";
            GrdRmMap[0, 4] = "BLANK";
            GrdRmMap[1, 4] = "Width";
            GrdRmMap[0, 5] = "BLANK";
            GrdRmMap[1, 5] = "Thickness";
            GrdRmMap[0, 6] = "BLANK";
            GrdRmMap[1, 6] = "Weight";
            GrdRmMap[0, 7] = "BLANK";
            GrdRmMap[1, 7] = "Shape";
            GrdRmMap[0, 8] = "BLANK";
            GrdRmMap[1, 8] = "Standard";
            GrdRmMap[0, 9] = "BLANK";
            GrdRmMap[1, 9] = "Grade";

            GrdRmMap[0, 10] = "SHEET";
            GrdRmMap[1, 10] = "Item Code";
            GrdRmMap[0, 11] = "SHEET";
            GrdRmMap[1, 11] = "Item Name";
            GrdRmMap[0, 12] = "SHEET";
            GrdRmMap[1, 12] = "Length";
            GrdRmMap[0, 13] = "SHEET";
            GrdRmMap[1, 13] = "Width";
            GrdRmMap[0, 14] = "SHEET";
            GrdRmMap[1, 14] = "Thickness";
            GrdRmMap[0, 15] = "SHEET";
            GrdRmMap[1, 15] = "Weight";
            GrdRmMap[0, 16] = "SHEET";
            GrdRmMap[1, 16] = "Shape";
            GrdRmMap[0, 17] = "SHEET";
            GrdRmMap[1, 17] = "Standard";
            GrdRmMap[0, 18] = "SHEET";
            GrdRmMap[1, 18] = "Grade";

            GrdRmMap[0, 19] = "NCPD Yield";
            GrdRmMap[1, 19] = "NCPD Yield";

            GrdRmMap.Cols[0].Width = 50;
            GrdRmMap.Cols[1].Width = 150;
            GrdRmMap.Cols[2].Width = 200;
            GrdRmMap.Cols[3].Width = 100;
            GrdRmMap.Cols[4].Width = 100;
            GrdRmMap.Cols[5].Width = 100;
            GrdRmMap.Cols[6].Width = 100;
            GrdRmMap.Cols[7].Width = 100;
            GrdRmMap.Cols[8].Width = 100;
            GrdRmMap.Cols[9].Width = 100;
            GrdRmMap.Cols[10].Width = 150;
            GrdRmMap.Cols[11].Width = 200;
            GrdRmMap.Cols[12].Width = 100;
            GrdRmMap.Cols[13].Width = 100;
            GrdRmMap.Cols[14].Width = 100;
            GrdRmMap.Cols[15].Width = 100;
            GrdRmMap.Cols[16].Width = 100;
            GrdRmMap.Cols[17].Width = 100;
            GrdRmMap.Cols[18].Width = 100;
            GrdRmMap.Cols[19].Width = 100;

            GrdRmMap.Cols[0].AllowEditing = false;
            GrdRmMap.Cols[1].AllowEditing = false;
            GrdRmMap.Cols[2].AllowEditing = false;
            GrdRmMap.Cols[3].AllowEditing = false;
            GrdRmMap.Cols[4].AllowEditing = false;
            GrdRmMap.Cols[5].AllowEditing = false;
            GrdRmMap.Cols[6].AllowEditing = false;
            GrdRmMap.Cols[7].AllowEditing = false;
            GrdRmMap.Cols[8].AllowEditing = false;
            GrdRmMap.Cols[9].AllowEditing = false;
            GrdRmMap.Cols[10].AllowEditing = false;
            GrdRmMap.Cols[11].AllowEditing = false;
            GrdRmMap.Cols[12].AllowEditing = false;
            GrdRmMap.Cols[13].AllowEditing = false;
            GrdRmMap.Cols[14].AllowEditing = false;
            GrdRmMap.Cols[15].AllowEditing = false;
            GrdRmMap.Cols[16].AllowEditing = false;
            GrdRmMap.Cols[17].AllowEditing = false;
            GrdRmMap.Cols[18].AllowEditing = false;
            GrdRmMap.Cols[19].AllowEditing = true;


            //GrdRmMap.Cols[0].StyleNew.BackColor = Color.CadetBlue;
            GrdRmMap.Cols[1].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[2].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[3].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[4].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[5].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[6].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[7].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[8].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[9].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[10].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[11].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[12].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[13].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[14].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[15].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[16].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[17].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[18].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[19].StyleNew.BackColor = Color.LightSalmon;
            GrdRmMap.Rows[0].AllowMerging = true;
            GrdRmMap.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdRmMap.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdRmMap.Cols[0].AllowMerging = true;
            GrdRmMap.Cols[19].AllowMerging = true;
        }
        private void Header1()
        {
            GrdRmMap.Rows.Count = 2;
            GrdRmMap.Rows.Fixed = 2;
            GrdRmMap.Cols.Count = 20;

            GrdRmMap[0, 0] = "SI NO";
            GrdRmMap[1, 0] = "SI NO";

            GrdRmMap[0, 1] = "BLANK";
            GrdRmMap[1, 1] = "Item Code";
            GrdRmMap[0, 2] = "BLANK";
            GrdRmMap[1, 2] = "Item Name";
            GrdRmMap[0, 3] = "BLANK";
            GrdRmMap[1, 3] = "Length";
            GrdRmMap[0, 4] = "BLANK";
            GrdRmMap[1, 4] = "Width";
            GrdRmMap[0, 5] = "BLANK";
            GrdRmMap[1, 5] = "Thickness";
            GrdRmMap[0, 6] = "BLANK";
            GrdRmMap[1, 6] = "Weight";
            GrdRmMap[0, 7] = "BLANK";
            GrdRmMap[1, 7] = "Shape";
            GrdRmMap[0, 8] = "BLANK";
            GrdRmMap[1, 8] = "Standard";
            GrdRmMap[0, 9] = "BLANK";
            GrdRmMap[1, 9] = "Grade";

            GrdRmMap[0, 10] = "SHEET";
            GrdRmMap[1, 10] = "Item Code";
            GrdRmMap[0, 11] = "SHEET";
            GrdRmMap[1, 11] = "Item Name";
            GrdRmMap[0, 12] = "SHEET";
            GrdRmMap[1, 12] = "Length";
            GrdRmMap[0, 13] = "SHEET";
            GrdRmMap[1, 13] = "Width";
            GrdRmMap[0, 14] = "SHEET";
            GrdRmMap[1, 14] = "Thickness";
            GrdRmMap[0, 15] = "SHEET";
            GrdRmMap[1, 15] = "Weight";
            GrdRmMap[0, 16] = "SHEET";
            GrdRmMap[1, 16] = "Shape";
            GrdRmMap[0, 17] = "SHEET";
            GrdRmMap[1, 17] = "Standard";
            GrdRmMap[0, 18] = "SHEET";
            GrdRmMap[1, 18] = "Grade";
           
            GrdRmMap[0, 19] = "NCPD Yield";
            GrdRmMap[1, 19] = "NCPD Yield";

            GrdRmMap.Cols[0].Width = 50;
            GrdRmMap.Cols[1].Width = 150;
            GrdRmMap.Cols[2].Width = 200;
            GrdRmMap.Cols[3].Width = 100;
            GrdRmMap.Cols[4].Width = 100;
            GrdRmMap.Cols[5].Width = 100;
            GrdRmMap.Cols[6].Width = 100;
            GrdRmMap.Cols[7].Width = 100;
            GrdRmMap.Cols[8].Width = 100;
            GrdRmMap.Cols[9].Width = 100;
            GrdRmMap.Cols[10].Width = 150;
            GrdRmMap.Cols[11].Width = 200;
            GrdRmMap.Cols[12].Width = 100;
            GrdRmMap.Cols[13].Width = 100;
            GrdRmMap.Cols[14].Width = 100;
            GrdRmMap.Cols[15].Width = 100;
            GrdRmMap.Cols[16].Width = 100;
            GrdRmMap.Cols[17].Width = 100;
            GrdRmMap.Cols[18].Width = 100;
            GrdRmMap.Cols[19].Width = 100;

            GrdRmMap.Cols[0].AllowEditing = false;
            GrdRmMap.Cols[1].AllowEditing = false;
            GrdRmMap.Cols[2].AllowEditing = false;
            GrdRmMap.Cols[3].AllowEditing = false;
            GrdRmMap.Cols[4].AllowEditing = false;
            GrdRmMap.Cols[5].AllowEditing = false;
            GrdRmMap.Cols[6].AllowEditing = false;
            GrdRmMap.Cols[7].AllowEditing = false;
            GrdRmMap.Cols[8].AllowEditing = false;
            GrdRmMap.Cols[9].AllowEditing = false;
            GrdRmMap.Cols[10].AllowEditing = false;
            GrdRmMap.Cols[11].AllowEditing = false;
            GrdRmMap.Cols[12].AllowEditing = false;
            GrdRmMap.Cols[13].AllowEditing = false;
            GrdRmMap.Cols[14].AllowEditing = false;
            GrdRmMap.Cols[15].AllowEditing = false;
            GrdRmMap.Cols[16].AllowEditing = false;
            GrdRmMap.Cols[17].AllowEditing = false;
            GrdRmMap.Cols[18].AllowEditing = false;
            GrdRmMap.Cols[19].AllowEditing = true;


           // GrdRmMap.Cols[0].StyleNew.BackColor = Color.CadetBlue;
            GrdRmMap.Cols[1].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[2].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[3].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[4].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[5].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[6].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[7].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[8].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[9].StyleNew.BackColor = Color.LightSkyBlue;
            GrdRmMap.Cols[10].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[11].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[12].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[13].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[14].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[15].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[16].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[17].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[18].StyleNew.BackColor = Color.LightGreen;
            GrdRmMap.Cols[19].StyleNew.BackColor = Color.LightSalmon;
            GrdRmMap.Rows[0].AllowMerging = true;
            GrdRmMap.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdRmMap.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdRmMap.Cols[0].AllowMerging = true;
            GrdRmMap.Cols[19].AllowMerging = true;
            RowHeaderNoComp(GrdRmMap);
        }
        public void Callsearch(string _strOpt)
        {
          
                switch (_strOpt)
                {
                    case "Blank":
                        SW.SWComSearch("Select Distinct a.ItemCode,a.ItemName,a.CustomerPartNo from  tbl_ItemHd a, Tbl_BOMDt b where a.MainGroup='RM' and a.ItemCode=b.MaterialCode and a.ItemCode not in (Select distinct BLitemcode from tbl_RMMapping)", "Blank", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.customerpartno", "Customer Part No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Sheet":
                        int CurRow = GrdRmMap.RowSel;
                        SW.SWComSearch("Select Distinct a.ItemCode,a.ItemName,a.CustomerPartNo from  tbl_ItemHd a where a.MainGroup='RM' and a.Itemcode<> '" + Convert.ToString(GrdRmMap[CurRow, 1]) + "'", "Sheet", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Desc", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                        case "EditItem":
                        SW.SWComSearch("Select a.BlItemcode,b.ItemName from Tbl_RMMapping a,Tbl_ItemHd b where a.BlItemcode=b.ItemCode", "EditItem", "a.BlItemcode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                        
                }
            
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Blank":
                    int CurRow = GrdRmMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(GrdRmMap, FrmView.listvar, 1))
                    {
                        // GrdflxSuppPrice.Rows.Add();
                        GrdRmMap[CurRow, 1] = FrmView.listvar;
                        GrdRmMap[CurRow, 2] = FrmView.ListSubVar;
                        GrdRmMap[CurRow, 3] = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow, 4] = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow, 5] = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow, 6] = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow, 7] = SW.SWGet_Name("ItemShape", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow, 8] = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow, 9] = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                          GrdRmMap[CurRow, 10] ="";
                          GrdRmMap[CurRow, 11] ="";
                          GrdRmMap[CurRow, 12] ="";
                          GrdRmMap[CurRow, 13] ="";
                          GrdRmMap[CurRow, 14] ="";
                          GrdRmMap[CurRow, 15] ="";
                          GrdRmMap[CurRow, 16] ="";
                          GrdRmMap[CurRow, 17] ="";
                          GrdRmMap[CurRow, 18] = "";
                    }
                    RowHeaderNoComp(GrdRmMap);
                    break;
                case "Sheet":
                    int CurRow1 = GrdRmMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(GrdRmMap, FrmView.listvar, 1))
                    {
                        // GrdflxSuppPrice.Rows.Add();
                        GrdRmMap[CurRow1, 10] = FrmView.listvar;
                        GrdRmMap[CurRow1, 11] = FrmView.ListSubVar;
                        GrdRmMap[CurRow1, 12] = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow1, 13] = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow1, 14] = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow1, 15] = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow1, 16] = SW.SWGet_Name("ItemShape", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow1, 17] = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        GrdRmMap[CurRow1, 18] = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                    }
                    RowHeaderNoComp(GrdRmMap);
                    break;
                case "EditItem":
                    txtSBLItemCode.Text = FrmView.listvar;
                    break;
            }
        }

        private void GrdRmMap_DoubleClick(object sender, EventArgs e)
        {
            if (GrdRmMap.ColSel == 1)
            {
                Callsearch("Blank");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                FrmV.ShowDialog(this);
            }
            if (GrdRmMap.ColSel == 10)
            {
                Callsearch("Sheet");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                FrmV.ShowDialog(this);
            }
        }

        private void GrdRmMap_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdRmMap.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Blank");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        //e.SuppressKeyPress = false;
                        //e.Handled = true;
                    }
                }
            }
            if (GrdRmMap.ColSel == 10)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sheet");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        //e.SuppressKeyPress = false;
                        //e.Handled = true;
                    }
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdRmMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdRmMap);
                    RowHeaderNoComp(GrdRmMap);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdRmMap);
                RowHeaderNoComp(GrdRmMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen2(GrdRmMap, GrdRmMap.Cols.Count, 13);
            }
        }
        public void RowHeaderNoComp(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 2; y++)
                {
                    GV[y + 2, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }
        private void GrdRmMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdRmMap.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Blank");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                    FrmV.ShowDialog(this);

                }
            }
            if (GrdRmMap.ColSel == 10)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Sheet");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                    FrmV.ShowDialog(this);

                }
            }
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void GrdRmMap_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdRmMap.Cols[19].Editor = this.textBox1;
        }

        private void GrdRmMap_AfterEdit(object sender, RowColEventArgs e)
        {
            Stringcheck();
        }
        private void Stringcheck()
        {
            for (int i = 0; i < GrdRmMap.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdRmMap[i + 1, 19]) == "")
                {
                    GrdRmMap[i + 1, 19] = "0.00";
                }


            }
        }

        private void FrmRMMapping_Load(object sender, EventArgs e)
        {
          
            // GrdflxSuppPrice.Rows.Count = 2;
          //  SW.SetFunctionalrights("Purchase", "Vendor Item Mapping");
            StrAction = "Save";
            Header();
            GrdRmMap.Cols[19].Editor = this.textBox1;
          
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdRmMap.Tag = "SSOOOOOOOSSOOOOOOON";
                StrAction = "Save";
            }
            else
            {
                GrdRmMap.Tag = "SSOOOOOOOSSOOOOOOON";
                StrAction = "Update";
            }
            if (SW.ValidateForm(this))
            {
                if (SW.SWFlxGridValidate2(GrdRmMap))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                    }
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
               // SW.SetFunctionalrights("Purchase", "Vendor Item Mapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);              
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                GrdRmMap.Rows.Count = 1;
                Header();
            }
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
           
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("BLItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RMItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("NCPD", typeof(String)));
      

            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 2; i < GrdRmMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["BLItemCode"] = Convert.ToString(GrdRmMap[i, 1]);
                DRow["RMItemCode"] = Convert.ToString(GrdRmMap[i, 10]);
                DRow["NCPD"] = Convert.ToString(GrdRmMap[i, 19]);            
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }            
            DtInsert = BL.InsertRMMapping( Type,MdlAuto.StrAccYear, MdlAuto.StrUserName, DtAllocate);
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show( DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRmMap.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                   // SW.SetFunctionalrights("Purchase", "Vendor Item Mapping");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");                   
                    FillGrid();
                    GrdRmMap.Rows.Count = 2;
                    Header();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
           
            
        }
        private void FillGrid()
        {
          //  SW.ApplicationLog("1/Vendor Vs Item Mapping/FillGrid/15");

            GrdERMMap.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.SelectRMMAP("", "FillGrid");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdERMMap.Rows.Add();
                    GrdERMMap[i + 1, 1] = DT.Rows[i]["BLItemCode"].ToString();
                    GrdERMMap[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["BLItemCode"].ToString());
                    GrdERMMap[i + 1, 3] = DT.Rows[i]["RMItemCode"].ToString();
                    GrdERMMap[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdERMMap[i + 1, 5] = DT.Rows[i]["NCPD"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdERMMap);
           // SW.ApplicationLog("1/Vendor Vs Item Mapping/FillGrid/16");
        }

        private void TblCtrlRMMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblCtrlRMMap.SelectedTab.Text == "Edit")
            {

                SW.SWCntrlsClear(this);
                GrdRmMap.Rows.Count = 1;
                Header();
               
                StrAction = "Save";
                FillGrid();
                StrAction = "Cancel";
             
                //if (MdlAuto.ModuleName == "Production")
                //{
                //    SW.SetFunctionalrights("Production", "Flow Process");
                //}

                SW.SWFormButtonStatus(this, "Cancel");
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    GrdRmMap.Rows.Count = 1;
                    Header();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                  
                }
            }
        }

        private void GrdERMMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (GrdERMMap.MouseRow > 0)
            {
                int selectedRow = GrdERMMap.Row;
                if (selectedRow != -2)
                {
                    if (Convert.ToString(GrdERMMap[selectedRow, 1]) != "")
                    {
                        if (GrdERMMap.ColSel == 6)
                        {
                         //   SW.SetFunctionalrights("Purchase", "Vendor Item Mapping");
                            StrAction = "Update";
                            DisplayDt(Convert.ToString(GrdERMMap[selectedRow, 1]));                         
                            SW.SWFormButtonStatus(this, "Update");                      
                            TblCtrlRMMap.SelectedTab = Add;
                            GrdERMMap.Col = 1;                          
                        }
                        else if (GrdERMMap.ColSel == 7)
                        {                         
                           //SW.SetFunctionalrights("Purchase", "Vendor Item Mapping");
                            //if (MdlAuto.StrDelete == "0")
                            //{
                            //    MessageBox.Show("Delete not allowed", CompanyName);
                            //    return;
                            //}
                                      GrdERMMap.Col = 1;                           
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            if (StrAction != "Update")
                                            {
                                            }
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                                                      
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.SelectRMMAP(Convert.ToString(GrdERMMap[selectedRow, 1]), "Delete"); 
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);                                      
                                                FillGrid();                                               
                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }
                                        }
                                        
                                    }
                               
                    }
                }
            }
        }
        public void DisplayDt(String BLCode)
        {
            Header1();
            DataTable DT = new DataTable();
            DT = BL.SelectRMMAP(BLCode, "SelectDt");
            int row = DT.Rows.Count;
            if (row > 0)
            {

                Header1();
                for (int i = 0; i < row; i++)
                {
                    GrdRmMap.Rows.Add();
                    GrdRmMap[i + 2, 1] = DT.Rows[i]["BLItemcode"].ToString();
                    GrdRmMap[i + 2, 2] = DT.Rows[i]["ItemName"].ToString();
                    GrdRmMap[i + 2, 3] = DT.Rows[i]["Length"].ToString();
                    GrdRmMap[i + 2, 4] = DT.Rows[i]["Width"].ToString();
                    GrdRmMap[i + 2, 5] = DT.Rows[i]["Thickness"].ToString();
                    GrdRmMap[i + 2, 6] = DT.Rows[i]["WeightQty"].ToString();
                    GrdRmMap[i + 2, 7] = DT.Rows[i]["ItemShape"].ToString();
                    GrdRmMap[i + 2, 8] = DT.Rows[i]["Standard"].ToString();
                    GrdRmMap[i + 2, 9] = DT.Rows[i]["Grade"].ToString();
                    GrdRmMap[i + 2, 10] = DT.Rows[i]["RMItemCode"].ToString();
                    GrdRmMap[i + 2, 11] = DT.Rows[i]["Item"].ToString();
                    GrdRmMap[i + 2, 12] = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 13] = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 14] = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 15] = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 16] = SW.SWGet_Name("ItemShape", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 17] = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 18] = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdRmMap[i + 2, 19] = DT.Rows[i]["NCPD"].ToString();
                
                    
                }
            }
            RowHeaderNoComp(GrdRmMap);           
        }

        private void txtSBLItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EditItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    //e.SuppressKeyPress = false;
                    //e.Handled = true;
                }
            }
        }

        private void txtSBLItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("EditItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RMMAP");
                FrmV.ShowDialog(this);

            }
        }

        private void txtSBLItemCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditItem");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RMMAP");
            FrmV.ShowDialog(this);
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
            txtSBLItemCode.Clear();
        }

        private void txtSBLItemCode_TextChanged(object sender, EventArgs e)
        {
            GrdERMMap.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.SelectRMMAP(txtSBLItemCode.Text, "Textchange");
            int row = DT.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdERMMap.Rows.Add();
                    GrdERMMap[i + 1, 1] = DT.Rows[i]["BLItemCode"].ToString();
                    GrdERMMap[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["BLItemCode"].ToString());
                    GrdERMMap[i + 1, 3] = DT.Rows[i]["RMItemCode"].ToString();
                    GrdERMMap[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["RMItemCode"].ToString());
                    GrdERMMap[i + 1, 5] = DT.Rows[i]["NCPD"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdERMMap);
        }

        private void FrmRMMapping_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
           // SW.SetFunctionalrights("Purchase", "Vendor Item Mapping");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }
    }
}
