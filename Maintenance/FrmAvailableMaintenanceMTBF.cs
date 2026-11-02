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
    public partial class FrmAvailableMaintenanceMTBF : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmAvailableMaintenanceMTBF()
        {
            InitializeComponent();
        }

        private void FrmShift_Load(object sender, EventArgs e)
        {
            TxtYear.Text = SWOT_MFG.MdlAuto.StrAccYearNew.Substring(SWOT_MFG.MdlAuto.StrAccYearNew.Length - 9, 4);
            string month = DateTime.Today.ToString("MMM");
            CmbMonth.Text = month;
            FlxMTBF[0, 0] = "SL.No";
            
        }

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillDate();
        }
        public void FillDate()
        {
            TxtYear.Text = SWOT_MFG.MdlAuto.StrAccYearNew.Substring(SWOT_MFG.MdlAuto.StrAccYearNew.Length - 9, 4);
            FlxMTBF.Rows.Count = 1;
            DataTable DS = new DataTable();
            int MonthNo = CmbMonth.SelectedIndex + 1;
            DS = BL.SelectMTBF("Date", Convert.ToString(MonthNo), TxtYear.Text, "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxMTBF.Rows.Add();
                    FlxMTBF[i + 1, 1] = DS.Rows[i]["AllDays"].ToString();
                    FlxMTBF[i + 1, 2] = true;
                    FlxMTBF[i + 1, 3] = true;
                    FlxMTBF[i + 1, 4] = true;
                }
                SW.SWRowHeaderNocomp(FlxMTBF);
            }
        }
        public void FillGrid()
        {
            GrdMTBF.Rows.Count = 1;
            DataTable DS = new DataTable();
            int MonthNo = comboBox1.SelectedIndex + 1;
            DS = BL.SelectMTBF("Fill", Convert.ToString(MonthNo), textBox1.Text, "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdMTBF.Rows.Add();
                    GrdMTBF[i + 1, 1] = DS.Rows[i]["Pmonth"].ToString();
                    GrdMTBF[i + 1, 2] = DS.Rows[i]["Pyear"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdMTBF);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            TxtYear.Text = SWOT_MFG.MdlAuto.StrAccYearNew.Substring(SWOT_MFG.MdlAuto.StrAccYearNew.Length - 9, 4);
            string month = DateTime.Today.ToString("MMM");
            CmbMonth.Text = month;
            FlxMTBF.Rows.Count = 1;
            DataTable DS = new DataTable();
            int MonthNo = CmbMonth.SelectedIndex + 1;
            DS = BL.SelectMTBF("Date", Convert.ToString(MonthNo), TxtYear.Text, "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxMTBF.Rows.Add();
                    FlxMTBF[i + 1, 1] = DS.Rows[i]["AllDays"].ToString();
                    FlxMTBF[i + 1, 2] = false;
                    FlxMTBF[i + 1, 3] = false;
                    FlxMTBF[i + 1, 4] = false;
                }
                SW.SWRowHeaderNocomp(FlxMTBF);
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
        private void ChangeRecord(string StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Pmonth", typeof(string)));
            DtData.Columns.Add(new DataColumn("Pyear", typeof(string)));
            DtData.Columns.Add(new DataColumn("Pdate", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftI", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftII", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftIII", typeof(string)));
            for (int i = 0; i < FlxMTBF.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["Pmonth"] = CmbMonth.Text;
                DRow["Pyear"] = TxtYear.Text;
                DRow["Pdate"] = Convert.ToString(FlxMTBF[i + 1, 1]);
                if (Convert.ToBoolean(FlxMTBF[i + 1, 2]) == true)
                {
                    DRow["ShiftI"] = "1";
                }
                else
                {
                    DRow["ShiftI"] = "0";
                }
                if (Convert.ToBoolean(FlxMTBF[i + 1, 3]) == true)
                {
                    DRow["ShiftII"] = "1";
                }
                else
                {
                    DRow["ShiftII"] = "0";
                }
                if (Convert.ToBoolean(FlxMTBF[i + 1, 4]) == true)
                {
                    DRow["ShiftIII"] = "1";
                }
                else
                {
                    DRow["ShiftIII"] = "0";
                }
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtInsert = BL.InsertMTBF(SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            Type, DtAllocate,CmbMonth.Text,TxtYear.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                TxtYear.Text = SWOT_MFG.MdlAuto.StrAccYearNew.Substring(SWOT_MFG.MdlAuto.StrAccYearNew.Length - 9, 4);
                string month = DateTime.Today.ToString("MMM");
                CmbMonth.Text = month;
                FlxMTBF.Rows.Count = 1;
                DataTable DS = new DataTable();
                int MonthNo = CmbMonth.SelectedIndex + 1;
                DS = BL.SelectMTBF("Date", Convert.ToString(MonthNo), TxtYear.Text, "", "");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlxMTBF.Rows.Add();
                        FlxMTBF[i + 1, 1] = DS.Rows[i]["AllDays"].ToString();
                        FlxMTBF[i + 1, 2] = false;
                        FlxMTBF[i + 1, 3] = false;
                        FlxMTBF[i + 1, 4] = false;
                    }
                    SW.SWRowHeaderNocomp(FlxMTBF);
                }
                FillGrid();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
        public void DisplayHeaderTable(String Month,String Year, String FlagType)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMTBF("SelectDt",Month,Year,"","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        CmbMonth.Text = dt.Rows[i]["Pmonth"].ToString();
                        TxtYear.Text = dt.Rows[i]["Pyear"].ToString();
                        FlxMTBF[i + 1, 1] = dt.Rows[i]["Pdate"].ToString();
                        if (Convert.ToDouble(dt.Rows[i]["ShiftI"].ToString()) == 1)
                        {
                            FlxMTBF[i + 1, 2] = true;
                        }
                        else
                        {
                            FlxMTBF[i + 1, 2] = false;
                        }
                        if (Convert.ToDouble(dt.Rows[i]["ShiftII"].ToString()) == 1)
                        {
                            FlxMTBF[i + 1, 3] = true;
                        }
                        else
                        {
                            FlxMTBF[i + 1, 3] = false;
                        }
                        if (Convert.ToDouble(dt.Rows[i]["ShiftIII"].ToString()) == 1)
                        {
                            FlxMTBF[i + 1, 4] = true;
                        }
                        else
                        {
                            FlxMTBF[i + 1, 4] = false;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void GrdMTBF_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdMTBF.Row;
                if (GrdMTBF.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (GrdMTBF.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Maintenance", "MTTR");
                            StrAction = "Update";
                            DisplayHeaderTable(Convert.ToString(GrdMTBF[selectedRow, 1]),Convert.ToString(GrdMTBF[selectedRow, 2]), "Select");
                            tabControl1.SelectedTab = tbadd;
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdMTBF.ColSel == 4)
                        {
                            SW.SetFunctionalrights("Maintenance", "MTTR");
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectMTBF("Delete",Convert.ToString(GrdMTBF[selectedRow, 1]),Convert.ToString(GrdMTBF[selectedRow, 2]),"","");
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
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid(); 
        }

        private void button1_Click(object sender, EventArgs e)
        {
            GrdMTBF.Rows.Count = 1;
            DataTable DS = new DataTable();
            int MonthNo = comboBox1.SelectedIndex + 1;
            DS = BL.SelectMTBF("Process", comboBox1.Text, textBox1.Text, "", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdMTBF.Rows.Add();
                    GrdMTBF[i + 1, 1] = DS.Rows[i]["Pmonth"].ToString();
                    GrdMTBF[i + 1, 2] = DS.Rows[i]["Pyear"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdMTBF);
            }
        }
    }
}
