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
    public partial class FrmProductionTarget : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmProductionTarget()
        {
            InitializeComponent();
        }

        private void FrmMTTRMTBRTarget_Load(object sender, EventArgs e)
        {
            txtAccyear.Text = SWOT_MFG.MdlAuto.StrAccYearNew;
            Fillgrid();
            FlxMTTR[0, 0] = "SL.No";
            SW.SWRowHeaderNocomp(FlxMTTR);
        }
        public void Fillgrid()
        {
            
            FlxMTTR[0, 0] = "SL.No";
            SW.SWRowHeaderNocomp(FlxMTTR);
            FlxMTTR[1, 1] = "APR";
            FlxMTTR[2, 1] = "MAY";
            FlxMTTR[3, 1] = "JUN";
            FlxMTTR[4, 1] = "JUL";
            FlxMTTR[5, 1] = "AUG";
            FlxMTTR[6, 1] = "SEP";
            FlxMTTR[7, 1] = "OCT";
            FlxMTTR[8, 1] = "NOV";
            FlxMTTR[9, 1] = "DEC";
            FlxMTTR[10, 1] = "JAN";
            FlxMTTR[11, 1] = "FEB";
            FlxMTTR[12, 1] = "MAR";
            FlxMTTR[1, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[2, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[3, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[4, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[5, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[6, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[7, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[8, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[9, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 9, 4);
            FlxMTTR[10, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 4, 4);
            FlxMTTR[11, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 4, 4);
            FlxMTTR[12, 2] = txtAccyear.Text.Substring(txtAccyear.Text.Length - 4, 4);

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
            DtData.Columns.Add(new DataColumn("AccYear", typeof(string)));
            DtData.Columns.Add(new DataColumn("Month", typeof(string)));
            DtData.Columns.Add(new DataColumn("Year", typeof(string)));
            DtData.Columns.Add(new DataColumn("MTTRTarget", typeof(string)));
            DtData.Columns.Add(new DataColumn("MTBRTarget", typeof(string)));
            DtData.Columns.Add(new DataColumn("UpTimeTarget", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < FlxMTTR.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["AccYear"] = txtAccyear.Text;
                DRow["Month"] = Convert.ToString(FlxMTTR[i + 1, 1]);
                DRow["Year"] = Convert.ToString(FlxMTTR[i + 1, 2]);
                DRow["MTTRTarget"] = Convert.ToString(FlxMTTR[i + 1, 3]);
                DRow["MTBRTarget"] = Convert.ToString(FlxMTTR[i + 1, 4]);
                DRow["UpTimeTarget"] = Convert.ToString(FlxMTTR[i + 1, 5]);
                DRow["Remarks"] = Convert.ToString(FlxMTTR[i + 1, 6]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }


            DtInsert = BL.InsertMTTR(SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            Type, DtAllocate, txtAccyear.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWFormButtonStatus(this, StrAction);
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                txtAccyear.Text = SWOT_MFG.MdlAuto.StrAccYearNew;
                FlxMTTR.Rows.Count = 1;
                FlxMTTR.Rows.Count = 13;
                Fillgrid();
                fillData();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            txtAccyear.Text = SWOT_MFG.MdlAuto.StrAccYearNew;
            FlxMTTR.Rows.Count = 1;
            FlxMTTR.Rows.Count = 13;
            Fillgrid();
        }
        public void fillData()
        {
            GrdMTTR.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.SelectMTTR("Fill","");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdMTTR.Rows.Add();
                    GrdMTTR[i + 1, 1] = DS.Rows[i]["AccYear"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdMTTR);
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            fillData();
        }
        public void DisplayHeaderTable(String AccYear, String FlagType)
        {
            try
            {
                FlxMTTR.Rows.Count = 13;
                DataTable dt = new DataTable();
                dt = BL.SelectMTTR("select",AccYear);
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        FlxMTTR[i + 1, 1] = dt.Rows[i]["Month"].ToString();
                        FlxMTTR[i + 1, 2] = dt.Rows[i]["Year"].ToString();
                        FlxMTTR[i + 1, 3] = dt.Rows[i]["MTTRTarget"].ToString();
                        FlxMTTR[i + 1, 4] = dt.Rows[i]["MTBRTarget"].ToString();
                        FlxMTTR[i + 1, 5] = dt.Rows[i]["UpTimeTarget"].ToString();
                        FlxMTTR[i + 1, 6] = dt.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void GrdMTTR_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = GrdMTTR.Row;
                if (GrdMTTR.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (GrdMTTR.ColSel == 2)
                        {
                            SW.SetFunctionalrights("Maintenance", "MTTR");
                            StrAction = "Update";
                            DisplayHeaderTable(Convert.ToString(GrdMTTR[selectedRow, 1]), "Select");
                            tabControl1.SelectedTab = tbadd;
                            SW.SWFormButtonStatus(this, "Update");
                        }
                        else if (GrdMTTR.ColSel == 3)
                        {
                            SW.SetFunctionalrights("Maintenance", "MTTR");
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectMTTR("Delete",  Convert.ToString(GrdMTTR[selectedRow, 1]));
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
                                fillData();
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

        private void tbedit_Click(object sender, EventArgs e)
        {

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            GrdMTTR.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.SelectMTTR("Fill", "");
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdMTTR.Rows.Add();
                    GrdMTTR[i + 1, 1] = DS.Rows[i]["AccYear"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdMTTR);
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Accyear":
                        SW.SWComSearch("SELECT distinct AccYear FROM Tbl_MTTR WHERE 1=1", "Location", "AccYear", "", this, "where", "AccYear", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Accyear":
                        txtsacc.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsacc_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Accyear");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MTTR");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtsacc_Enter(object sender, EventArgs e)
        {
            label21.Visible = true;
        }

        private void txtsacc_Leave(object sender, EventArgs e)
        {
            label21.Visible = false;
        }

        private void txtsacc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Accyear");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MTTR");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsacc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Accyear");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "MTTR");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtsacc_TextChanged(object sender, EventArgs e)
        {
            GrdMTTR.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.SelectMTTR("Fill", txtsacc.Text);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdMTTR.Rows.Add();
                    GrdMTTR[i + 1, 1] = DS.Rows[i]["AccYear"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdMTTR);
            }
        }

    }
}
