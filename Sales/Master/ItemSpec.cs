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
    public partial class ItemSpec : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction,ErrorResult;
        public ItemSpec()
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

                if (CmbTyp.Text == "")
                {
                    MessageBox.Show("Type should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CmbTyp.Focus();
                    return;
                }
       
                else
                {

                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);

                        }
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(String Flagtype)
        {
            try
            {
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("Description", typeof(string)));

                for (int i = 0; i < GrdItmSpec.Rows.Count - 1; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["Description"] = Convert.ToString(GrdItmSpec[i + 1, 1]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DtInsert = BL.InsertItemspec(CmbTyp.Text, TxtEntry.Text, DtAllocate, Flagtype);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show(DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                    SW.SWFormButtonStatus(this, StrAction);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    DtData.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    GrdItmSpec.Rows.Count = 1;
                    GrdItmSpec.Rows.Count = 2;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void ItemSpec_Load(object sender, EventArgs e)
        {
            TxtEntry.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
        }


        private void FillGrid()
        {
            try
            {
                DataTable dt = new DataTable();

                FlxGridType.Rows.Count = 1;
                dt = BL.DelItemspec("", "FillGrid");

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGridType.Rows.Add();
                        FlxGridType[i + 1, 1] = dt.Rows[i]["TypeName"].ToString();
                    }
                }
                 
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtType_TextChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();

                FlxGridType.Rows.Count = 1;
                dt = BL.DelItemspec(TxtType.Text, "TextChanged");

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxGridType.Rows.Add();
                        FlxGridType[i + 1, 1] = dt.Rows[i]["TypeName"].ToString();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FlxGridType_MouseClick(object sender, MouseEventArgs e)
        {
            //if (FlxGridType.MouseRow > 0)
            //{
            //    int selectedRow = FlxGridType.Row;

            //    if (FlxGridType.ColSel == 2)
            //    {
            //        StrAction = "Update";
            //        SW.SWFormButtonStatus(this, "Update");
            //        String Type = (Convert.ToString(FlxGridType[selectedRow, 1]));
            //        CmbTyp.Text = Type;
            //        tabControl1.SelectedTab = Tbpg1;
            //    }

            //    else if (FlxGridType.ColSel == 3)
            //    {
                   
            //        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //        {

            //            String Type = (Convert.ToString(FlxGridType[selectedRow, 1]));
            //            StrAction = "Save";
            //            SW.SWFormButtonStatus(this, "Save");
            //            String StrDeleteErrorResult;
            //            DataTable DeleteDtData = new DataTable();

            //            DeleteDtData = BL.DelItemspec(Type, "");
            //            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //            if (StrDeleteErrorResult == "No Error")
            //            {
            //                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
            //                SW.SWCntrlsClear(this);
            //                StrAction = "Save";
            //                SW.SWFormButtonStatus(this, "Save");
            //            }

            //            else
            //            {
            //                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //            }
            //        }
            //    }

            //}
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    SW.SWRowHeaderNocomp(FlxGridType);
                    FlxGridType.Rows.Count = 1;
                    FlxGridType.Rows.Count = 2;
                    TxtType.Clear();
                    FillGrid();
                    if (Convert.ToDouble(FlxGridType.Rows.Count) > 1)
                    {
                        TxtType.Clear();
                        FillGrid();
                    }
                    else
                    {

                        FillGrid();
                    }
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdItmSpec.Rows.Count = 1;
                        GrdItmSpec.Rows.Count = 2;
                        StrAction = "Save";
                    }
                }
                SW.SWRowHeaderNocomp(FlxGridType);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGridType_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = FlxGridType.Row;
                if (Convert.ToString(FlxGridType[selectedRow, 1]) != "")
                {
                    if (FlxGridType.ColSel == 2)
                    {
                        StrAction = "Update";
                        tabControl1.SelectedTab = Tbpg1;
                        String TypeN = Convert.ToString(FlxGridType[selectedRow, 1]);
                        DisplayTable(TypeN);
                        SW.SWFormButtonStatus(this, "Update");
                    }


                    else if (FlxGridType.ColSel == 3)
                    {
                        FlxGridType.Col = 1;

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            String TypeN = Convert.ToString(FlxGridType[selectedRow, 1]);
                            DeleteDtData = BL.DelItemspec(TypeN, "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }

                            FillGrid();
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            BtnSubmit.Text = "&Submit";
                            StrAction = "Save";
                        }
                    }
                }
                SW.SWRowHeaderNocomp(FlxGridType);
            }


            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayTable(String TypeN)
        {
            try
            {
                DataTable dt = new DataTable();

                GrdItmSpec.Rows.Count = 1;
                dt = BL.DelItemspec(TypeN, "Fill");

                CmbTyp.Text = dt.Rows[0]["TypeName"].ToString();
                TxtEntry.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdItmSpec.Rows.Add();
                        GrdItmSpec[i + 1, 1] = dt.Rows[i]["Description"].ToString();
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtType.Clear();
            FillGrid();
        }

        private void GrdItmSpec_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItmSpec.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItmSpec);
                    SW.SWRowHeaderNocomp(GrdItmSpec);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdItmSpec);
                SW.SWRowHeaderNocomp(GrdItmSpec);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItmSpec, GrdItmSpec.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(GrdItmSpec);
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "TypeNew":
                    SW.SWComSearch("Select distinct TypeName from Tbl_ItemspecNew", "TypeNew", "TypeName", "", this, "", "Type Name", "", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "TypeNew":
                    TxtType.Text = FrmView.listvar;
                    break;
            }
        }

        private void TxtType_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("TypeNew");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemSpecNew");
            FrmV.ShowDialog(this);
        }

        private void TxtType_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("TypeNew");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemSpecNew");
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

        private void TxtType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("TypeNew");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ItemSpecNew");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            GrdItmSpec.Rows.Count = 1;
            GrdItmSpec.Rows.Count = 2;
        }
    }
}
