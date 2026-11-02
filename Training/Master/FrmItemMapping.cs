using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmItemMapping : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmItemMapping()
        {
            InitializeComponent();
        }

        private void FrmItemMapping_Load(object sender, EventArgs e)
        {
            //SW.SetFunctionalrights("Training", "Dimension Master");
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
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("StorageItemCallSearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Itemcode":
                        SW.SWComSearch("StorageItemCallSearch", "Itemcode", "Itemcode", "", "", "", "", "", "", "", "", "");
                        break;
                }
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
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtSLCode.Text = FrmViewNew.listvar;
                        TxtSLName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Itemcode":
                       int RowCount = FlxTrainer.RowSel;
                       RowCount = FlxTrainer.RowSel;
                       DataTable dt = new DataTable();
                       dt = BL.InsertStorageItemMapping("count", FrmViewNew.listvar, new DataTable(), "");
                       if (dt.Rows.Count == 0)
                       {
                           if (SW.SWFlexGridCheckReapted(FlxTrainer, FrmViewNew.listvar, 1))
                           {
                               RowCount = FlxTrainer.Rows.Count;
                               FlxTrainer[RowCount - 1, 1] = FrmViewNew.listvar;
                               FlxTrainer[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                               FlxTrainer[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                               FlxTrainer[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                               FlxTrainer.Select(RowCount - 1, 4, true);
                           }
                           else
                           {
                               MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                           }
                       }
                       else
                       {
                           MessageBox.Show("This Item Already Exists", SW.strCompanyName);
                       }
                       SW.SWRowHeaderNocomp(FlxTrainer);
                       break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Location", typeof(string)));
            DtData.Columns.Add(new DataColumn("Itemcode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < FlxTrainer.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Location"] = TxtSLCode.Text;
                DRow["Itemcode"] = Convert.ToString(FlxTrainer[i + 1, 1]);
                DRow["ItemName"] = Convert.ToString(FlxTrainer[i + 1, 2]);
                DRow["CustomerPartNo"] = Convert.ToString(FlxTrainer[i + 1, 3]);
                DRow["Uom"] = Convert.ToString(FlxTrainer[i + 1, 4]);
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtInsert = BL.InsertStorageItemMapping(FlagType, TxtSLCode.Text, DtAllocate, MdlAuto.StrUserName);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Training", "Dimension Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxTrainer.Rows.Count = 1;
                FlxTrainer.Rows.Count = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid(String Type)
        {
            DataTable Filldt = new DataTable();
            FlxTrainer.Rows.Count = 1;
            FlxTrainer.Rows.Count = 2;
            Filldt = BL.InsertStorageItemMapping("getdata", Type, new DataTable(), "");
            if (Filldt.Rows.Count > 0)
            {
                FlxTrainer.Rows.Count = 1;
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxTrainer.Rows.Add();
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["Itemcode"]);
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 2] = Convert.ToString(Filldt.Rows[i]["ItemName"]);
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 3] = Convert.ToString(Filldt.Rows[i]["CustomerPartNo"]);
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 4] = Convert.ToString(Filldt.Rows[i]["Uom"]);
                }
            }
            SW.SWRowHeaderNoComp(FlxTrainer);
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxTrainer.Rows.Count = 1;
                    FlxTrainer.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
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

        private void TxtSLName_TextChanged(object sender, EventArgs e)
        {
            FillGrid(TxtSLCode.Text);
        }

        private void TxtSLName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StorageItemMapping");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLName_Enter(object sender, EventArgs e)
        {
            LblHlp.Visible = true;
        }

        private void TxtSLName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StorageItemMapping");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StorageItemMapping");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLName_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
        }

        private void FlxTrainer_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlxTrainer.RowSel >= 1)
                {
                    if (FlxTrainer.MouseRow > 0)
                    {
                        if (FlxTrainer.ColSel == 1)
                        {
                            Callsearch("Itemcode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StorageItemMapping");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxTrainer_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxTrainer.RowSel >= 1)
            {

                //if (FlxTrainer.MouseRow > 0)
                //{
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StorageItemMapping");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                 
                    if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(FlxTrainer);
                        SW.SWRowHeaderNocomp(FlxTrainer);
                    }
                    else if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(FlxTrainer, FlxTrainer.Cols.Count, 13);
                    }
               // }
                SW.SWRowHeaderNocomp(FlxTrainer);
            }
        }

        private void FlxTrainer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (FlxTrainer.RowSel >= 1)
                {
                    if (FlxTrainer.ColSel == 1)
                    {
                        Callsearch("Itemcode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StorageItemMapping");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
