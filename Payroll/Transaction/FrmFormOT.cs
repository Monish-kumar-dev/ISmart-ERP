using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmFormOT : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int COMinutes = 0;
        String StrAction, StrErrorResult;

        public FrmFormOT()
        {
            InitializeComponent();
        }

        private void FrmFormOT_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SetFunctionalrights("HR", "OT Form");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
        }

        private void Btnprocess_Click(object sender, EventArgs e)
        {
            if (TxtOTDate.Text != "")
            {
                FlxGrdOTForm.Rows.Count = 1;
                DataTable Dt = new DataTable();
                Dt = BL.SelectFormOT("Process", TxtOTDate.Text);
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        FlxGrdOTForm.Rows.Add();
                        FlxGrdOTForm[i + 1, 1] = Dt.Rows[i]["EmployeeCode"];
                        FlxGrdOTForm[i + 1, 2] = Dt.Rows[i]["EmployeeName"];
                        FlxGrdOTForm[i + 1, 3] = Dt.Rows[i]["ShiftName"];
                        FlxGrdOTForm[i + 1, 4] = Convert.ToString(Dt.Rows[i]["OTHours"]);
                        FlxGrdOTForm[i + 1, 5] = Dt.Rows[i]["CompensationType"];
                    }
                    SW.SWRowHeaderNocomp(FlxGrdOTForm);
                    FlxGrdOTForm.AutoSizeCols();

                }
                else
                {
                    FlxGrdOTForm.Rows.Count = 2;
                }
            }
            else
            {
                MessageBox.Show("OT Date Should not be empty");
            }

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtOTDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                    string Data="";
                    for (int i = 1; i < FlxGrdOTForm.Rows.Count; i++)
                    {
                        Data += Convert.ToString(FlxGrdOTForm[i, 5]);
                    }

                    if (Data == "")
                    {
                        MessageBox.Show("Please process atleast one employee");
                        return;
                    }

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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertRuleEngine(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertRuleEngine(StrFlagtype);
            }
        }

        private void InsertRuleEngine(String Type)
        {
            DataTable dt = new DataTable();
            DataTable dtData = new DataTable();
            DataTable dtallowcate = new DataTable();
            DataRow DtRow = null;

            dtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("CompensationType", typeof(String)));
            dtData.Columns.Add(new DataColumn("OTHours", typeof(String)));

            for (int i = 1; i < FlxGrdOTForm.Rows.Count; i++)
            {
                if (Convert.ToString(FlxGrdOTForm[i, 5]) != "")
                {
                    DtRow = dtData.NewRow();
                    DtRow["EmployeeCode"] = FlxGrdOTForm[i, 1];
                    DtRow["CompensationType"] = FlxGrdOTForm[i, 5];
                    DtRow["OTHours"] = FlxGrdOTForm[i, 4]; ;
                    dtData.Rows.Add(DtRow);
                    dtallowcate = dtData;
                }
            }

            dt = BL.InsertFormOT(TxtOTDate.Text, MdlAuto.StrAccYear, Type, MdlAuto.StrUserName, dtData);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "OT Form");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                FlxGrdOTForm.Rows.Count = 1;
                FlxGrdOTForm.Rows.Count = 2;
                DTP1.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "OT Form");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxGrdOTForm.Rows.Count = 1;
                FlxGrdOTForm.Rows.Count = 2;
                DTP1.Enabled = true;
            }
        }

        private void FlxGrdOTForm_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            if (Convert.ToString(FlxGrdOTForm[FlxGrdOTForm.RowSel, 5]) == "Compensatory Time Off" || Convert.ToString(FlxGrdOTForm[FlxGrdOTForm.RowSel, 5]) == "Paid Salary")
            {
                COMinutes = Convert.ToInt16(SW.SWGet_Name("MinimumEligibleCo", "RuleEngineHd", "1", "1"));
                int DHours = Convert.ToInt32(Convert.ToDateTime(FlxGrdOTForm[FlxGrdOTForm.RowSel, 4]).Hour);
                int Dminute = Convert.ToInt32(Convert.ToDateTime(FlxGrdOTForm[FlxGrdOTForm.RowSel, 4]).Minute);
                TimeSpan OTDate = new TimeSpan(DHours, Dminute, 0);
                int OTmin =Convert.ToInt16(OTDate.TotalMinutes);
                int hours = (Convert.ToInt16(COMinutes) - Convert.ToInt16(COMinutes) % 60) / 60;
                string Final = "" + hours + ":" + (Convert.ToInt16(COMinutes) - hours * 60);
                if (OTmin < COMinutes)
                {
                    MessageBox.Show("Minimum Hours Eligible For " + Convert.ToString(FlxGrdOTForm[FlxGrdOTForm.RowSel, 5]) + " : " + Final);
                    FlxGrdOTForm[FlxGrdOTForm.RowSel, 5] = "";
                }
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void FillGrid()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectFormOT("FillGrid", MdlAuto.StrAccYear);
            //FlxSRuleEngine.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
                //for (int i = 0; i < Dt.Rows.Count; i++)
                //{
                //    FlxSRuleEngine.Rows.Add();
                //    FlxSRuleEngine[i + 1, 1] = Convert.ToDateTime(Dt.Rows[i]["OTDate"]).ToString("dd/MM/yyyy");
                //}
                FlxSRuleEngine.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxSRuleEngine);
            }
        }

        private void FillGrid1()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectFormOT("ShowAll", MdlAuto.StrAccYear);
            if (Dt.Rows.Count > 0)
            {
              
                FlxSRuleEngine.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxSRuleEngine);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectFormOT("FillGrid1", textBox1.Text);
            //FlxSRuleEngine.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
                //for (int i = 0; i < Dt.Rows.Count; i++)
                //{
                //    FlxSRuleEngine.Rows.Add();
                //    FlxSRuleEngine[i + 1, 1] = Convert.ToDateTime(Dt.Rows[i]["OTDate"]).ToString("dd/MM/yyyy");
                //}
                FlxSRuleEngine.DataSource = Dt;
                SW.SWRowHeaderNocomp(FlxSRuleEngine);
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {
                FillGrid();
                textBox1.Focus();
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
        }

        private void FlxSRuleEngine_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlxSRuleEngine.Row;
            int CurrentRow1 = FlxSRuleEngine.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxSRuleEngine[CurrentRow, 1]) != "")
                {
                    if (FlxSRuleEngine.ColSel == 2)
                    {
                        SW.SetFunctionalrights("HR", "OT Form");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        tabControl1.SelectedTab = Add;
                        DTP1.Enabled = false;
                        DataTable dt = new DataTable();
                        dt = BL.SelectFormOT("SelectHd", Convert.ToString(FlxSRuleEngine[CurrentRow, 1]));
                        FlxGrdOTForm.Rows.Count = 1;
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                TxtOTDate.Text = Convert.ToString(FlxSRuleEngine[CurrentRow, 1]);
                                FlxGrdOTForm.Rows.Add();
                                FlxGrdOTForm[i + 1, 1] = dt.Rows[i]["EmployeeCode"];
                                FlxGrdOTForm[i + 1, 2] = dt.Rows[i]["EmployeeName"];
                                FlxGrdOTForm[i + 1, 3] = dt.Rows[i]["ShiftName"];
                                FlxGrdOTForm[i + 1, 4] = Convert.ToString(dt.Rows[i]["OTHours"]);
                                FlxGrdOTForm[i + 1, 5] = Convert.ToString(dt.Rows[i]["CompensationType"]);
                            }
                            SW.SWRowHeaderNocomp(FlxGrdOTForm);
                            FlxGrdOTForm.AutoSizeCols();
                        }
                        else
                        {
                            FlxGrdOTForm.Rows.Count = 2;
                        }
                        FlxSRuleEngine.Col = 1;

                    }
                    else if (FlxSRuleEngine.ColSel == 3)
                    {
                        SW.SetFunctionalrights("HR", "OT Form");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectFormOT("Delete", Convert.ToString(FlxSRuleEngine[CurrentRow, 1]));
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FlxSRuleEngine.Col = 1;
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                        FlxSRuleEngine.Col = 1;
                    }
                }
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            textBox1.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void FrmFormOT_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.TaskManagerClosing)
            {
                SqlConnection con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                SqlDataReader TheReader = cmd.ExecuteReader();
                TheReader.Close();
                con.Close();
                Environment.Exit(0);
            }
            SW.SetFunctionalrights("HR", "OT Form");
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtOTDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtOTDate);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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
    }
}
