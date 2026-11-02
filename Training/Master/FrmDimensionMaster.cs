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
    public partial class FrmDimensionMaster : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int _intIncNo;
        public FrmDimensionMaster()
        {
            InitializeComponent();
        }

        private void FrmDimensionMaster_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Dimension Master");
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
        private void InsertTable(String FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("Dimension", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < FlxTrainer.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Type"] =CmbType.Text;
                DRow["Dimension"] = Convert.ToString(FlxTrainer[i + 1, 1]);
                DRow["SlNo"] = Convert.ToInt64(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtInsert = BL.InsertDimensionmaster(FlagType, CmbType.Text, DtAllocate, MdlAuto.StrUserName,CmbScreenType.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Dimension Master");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbType.SelectedIndex = -1;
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
            Filldt = BL.InsertDimensionmaster("getdata", Type, new DataTable(), "","");
            if (Filldt.Rows.Count > 0)
            {
                FlxTrainer.Rows.Count = 1;
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlxTrainer.Rows.Add();
                    FlxTrainer[FlxTrainer.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["Dimension"]);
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
                    SW.SetFunctionalrights("Training", "Dimension Master");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    CmbType.SelectedIndex = -1;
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

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid(CmbType.Text);

        }

        private void FlxTrainer_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxTrainer.RowSel >= 1)
            {
               
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    int keyCode = (int)Keys.F1;
                    if (e.KeyCode == Keys.F2)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            int selectedRow = FlxTrainer.Row;
                            if (FlxTrainer.Rows.Count > 1)
                            {
                                SW.C1RowDeleteNew(FlxTrainer);
                                SW.SWRowHeaderNocomp(FlxTrainer);
                            }
                        }
                    }
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = FlxTrainer.RowSel;
                        int Col = FlxTrainer.ColSel;
                        FlxTrainer.Clear(ClearFlags.Content, Row, Col);
                    }
                    else if (e.KeyCode == Keys.F3)
                    {
                        SW.C1RowInsert(FlxTrainer);
                        SW.SWRowHeaderNocomp(FlxTrainer);
                    }
                    else if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        SW.SWFlexLastColRowGen(FlxTrainer, FlxTrainer.Cols.Count, 13);
                    }
                  
                }
            SW.SWRowHeaderNocomp(FlxTrainer);
            
        }

        private void CmbScreenType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbScreenType.Text == "Feedback")
            {
                CmbType.Visible = true;
                label1.Visible = true;
                CmbType.Items.Clear();
                CmbType.Items.Add("CONTENT");
                CmbType.Items.Add("FACILITY");
                CmbType.Items.Add("OVERALL");
                CmbType.Items.Add("TRAINER");

            }
            else if (CmbScreenType.Text == "Evaluation")
            {
                CmbType.Visible = true;
                label1.Visible = true;
                CmbType.Items.Clear();
                CmbType.Items.Add("Learning & Behaviour");
                CmbType.Items.Add("Application & Results");
            }
            else if (CmbScreenType.Text == "Cell Leader Description")
            {
                CmbType.Visible = false;
                label1.Visible = false;
                DataTable Filldt = new DataTable();
                FlxTrainer.Rows.Count = 1;
                FlxTrainer.Rows.Count = 2;
                Filldt = BL.InsertDimensionmaster("getdata1", "", new DataTable(), "", CmbScreenType.Text);
                if (Filldt.Rows.Count > 0)
                {
                    FlxTrainer.Rows.Count = 1;
                    for (int i = 0; i < Filldt.Rows.Count; i++)
                    {
                        FlxTrainer.Rows.Add();
                        FlxTrainer[FlxTrainer.Rows.Count - 1, 1] = Convert.ToString(Filldt.Rows[i]["Dimension"]);
                    }
                }
                SW.SWRowHeaderNoComp(FlxTrainer);
            }
        }

        private void CmbType_Enter(object sender, EventArgs e)
        {
            if (CmbScreenType.Text == "")
            {
                MessageBox.Show("Screen Type Sholud not be Empty", SW.strCompanyName);
                CmbScreenType.Focus();
            }
        }

        private void FlxTrainer_MouseMove(object sender, MouseEventArgs e)
        {
            int selectedRow = FlxTrainer.Row;
            string tip;
            if (Convert.ToString(FlxTrainer[selectedRow, FlxTrainer.MouseCol]) != "")
            {
                tip = Convert.ToString(FlxTrainer[selectedRow, FlxTrainer.MouseCol]);
                toolTip1.SetToolTip(FlxTrainer, tip);
            }
        }

        private void FlxTrainer_KeyPress(object sender, KeyPressEventArgs e)
        {
            //int selectedRow = FlxTrainer.Row;
            //if (Convert.ToString(FlxTrainer[selectedRow, 1]).Replace("&nbsp;", "").Replace("<br />", "").Trim().Length <= 0)
            //{
            //    if (e.KeyChar == ' ')
            //    {
            //        return;
            //    }
            //}
        }
    }
}
