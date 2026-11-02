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
    public partial class FrmEmployeeLevelDetails : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc, ErrorResult;
        public FrmEmployeeLevelDetails()
        {
            InitializeComponent();
        }

        private void FrmEmployeeLevelDetails_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Employee Level Details");
            Process();
        }
        private void Process()
        {
            FlxEmployeeLevel.Rows = 1;
            FlxEmployeeLevel.Cols = 2;
            FlxEmployeeLevel.FixedCols = 2;
            FlxEmployeeLevel.FrozenCols = 2;
            FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 0] = "Employee Code";
            FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 1] = "Employee Name";
            DataTable dt = new DataTable();
            DataTable dtEmp = new DataTable();
            DataTable Data = new DataTable();
            dt = BL.SelectEmployeeLevelDetails("Operation", "");
            dtEmp = BL.SelectEmployeeLevelDetails("Process", "");
            Data = BL.SelectEmployeeLevelDetails("EmployeeLevel", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxEmployeeLevel.Cols += 1;
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, FlxEmployeeLevel.Cols - 1] = Convert.ToString(dt.Rows[i]["Operation"]);
                }
            }
            if (dtEmp.Rows.Count > 0)
            {
                for (int i = 0; i < dtEmp.Rows.Count; i++)
                {
                    FlxEmployeeLevel.Rows += 1;
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 0] = Convert.ToString(dtEmp.Rows[i]["EmployeeCode"]);
                    FlxEmployeeLevel[FlxEmployeeLevel.Rows - 1, 1] = Convert.ToString(dtEmp.Rows[i]["EmployeeName"]);
                }
            }
            if (Data.Rows.Count > 0)
            {
                if (FlxEmployeeLevel.Cols > 0)
                {
                    if (FlxEmployeeLevel.Rows > 0)
                    {
                        for (int A = 1; A < FlxEmployeeLevel.Rows; A++)
                        {
                            for (int m = 2; m < FlxEmployeeLevel.Cols; m++)
                            {
                                var Results = from Row in Data.AsEnumerable()
                                              where Row.Field<string>("EmployeeCode") == Convert.ToString(FlxEmployeeLevel[A, 0]) &&
                                              Row.Field<string>("Operation") == Convert.ToString(FlxEmployeeLevel[0, m])
                                              select Row;
                                DataTable Found1 = new DataTable();
                                if (Results.Any())
                                {
                                    Found1 = Results.CopyToDataTable();
                                }
                                if (Found1.Rows.Count > 0)
                                {
                                    FlxEmployeeLevel[A, m] = Convert.ToString(Found1.Rows[0]["Level"]);
                                }
                            }
                        }
                    }
             

                }
            }
            //FlxEmployeeLevel.AllowEditing = true;
            FlxEmployeeLevel.ColumnCollection[0].AllowEditing = false;
            FlxEmployeeLevel.ColumnCollection[1].AllowEditing = false;
            FlxEmployeeLevel.AutoSizeCols();
        }

        private void FlxEmployeeLevel_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (FlxEmployeeLevel.RowSel >= 1)
                {
                    if (FlxEmployeeLevel.MouseRow > 0)
                    {
                        if (FlxEmployeeLevel.ColSel != 0 || FlxEmployeeLevel.ColSel != 1)
                        {
                            Callsearch("Level");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmployeeLevelDetails");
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
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Level":
                        SW.SWComSearch("LevelCallSearch", "LEVELNEW", "Level", "", "", "", "", "", "", "", "", "");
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

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Level":
                    int RowCount = FlxEmployeeLevel.Rows;
                    RowCount = FlxEmployeeLevel.Rows;
                    int ColsCount = FlxEmployeeLevel.ColSel;
                    if ((FlxEmployeeLevel.Row + 1) == RowCount)
                    {

                        RowCount = FlxEmployeeLevel.Row;
                        FlxEmployeeLevel[RowCount, ColsCount] = FrmViewNew.listvar;
                    }
                    else
                    {
                        int selectedRow = FlxEmployeeLevel.Row;
                        FlxEmployeeLevel[selectedRow, ColsCount] = FrmViewNew.listvar;
                    }
                    break;
            }

        }

        private void FlxEmployeeLevel_KeyDown(object sender, KeyEventArgs e)
        {
            if (FlxEmployeeLevel.RowSel >= 1)
            {
                if (FlxEmployeeLevel.MouseRow > 0)
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                    }
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (FlxEmployeeLevel.ColSel != 0 || FlxEmployeeLevel.ColSel != 1)
                        {
                            Callsearch("Level");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmployeeLevelDetails");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                    if (e.KeyCode == Keys.Delete)
                    {
                        int Row = FlxEmployeeLevel.RowSel;
                        int Col = FlxEmployeeLevel.ColSel;
                        FlxEmployeeLevel.Clear(ClearFlags.Content, Row, Col);
                    }
                }
            }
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
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Operation", typeof(string)));
            DtData.Columns.Add(new DataColumn("Level", typeof(string)));
            DtData.Columns.Add(new DataColumn("UserID", typeof(string)));
            DtData.Columns.Add(new DataColumn("SystemIp", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 1; i < FlxEmployeeLevel.Rows; i++)
            {
                for (int j = 2; j < FlxEmployeeLevel.Cols; j++)
                {
                    if (Convert.ToString(FlxEmployeeLevel[i, j]) != "")
                    {
                        DRow = DtData.NewRow();
                        DRow["EmployeeCode"] = Convert.ToString(FlxEmployeeLevel[i, 0]);
                        DRow["Operation"] = Convert.ToString(FlxEmployeeLevel[0, j]);
                        DRow["Level"] = Convert.ToString(FlxEmployeeLevel[i, j]);
                        DRow["UserID"] = MdlAuto.StrUserName;
                        DRow["SystemIp"] = MdlAuto.SystemIP;
                        DRow["SlNo"] = Convert.ToInt64(i);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }

            DtInsert = BL.InsertEmployeeLevelDetails(DtAllocate,"Insert");

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Training", "Employee Level Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                Process();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Training", "Employee Level Details");
            Process();
        }

        private void FlxEmployeeLevel_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (FlxEmployeeLevel.RowSel >= 1)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        if (FlxEmployeeLevel.ColSel != 1 || FlxEmployeeLevel.ColSel != 0)
                        {
                            Callsearch("Level");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EmployeeLevelDetails");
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
    }
}
