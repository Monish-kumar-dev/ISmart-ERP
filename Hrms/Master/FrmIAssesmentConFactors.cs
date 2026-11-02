using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmIAssesmentConFactors : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        // String StrAction, ErrorResult;
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        public FrmIAssesmentConFactors()
        {
            InitializeComponent();
        }

        private void FrmInterviewFactors_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmInterviewFactors_FormClosing(object sender, FormClosingEventArgs e)
        {

            try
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


                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Gate Inward");
                // BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void FrmInterviewFactors_Load(object sender, EventArgs e)
        {

            try
            {
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void Btnsubmit_Click(object sender, EventArgs e)
        {


            if (Btnsubmit.Text == "&Submit")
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
            if (SW.ValidateForm(this))
            {
                if (SW.SWFlxGridValidate(FlxGrdCustItemMap))
                {
                    if (Btnsubmit.Text != "&Submit")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
        }



        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCustItemMap(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCustItemMap(StrFlagtype);
            }
        }


        private void InsertCustItemMap(String Type)
        {
            if (StrAction == "Save")
            {
                // CodeGen();
            }
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConfidentialFactors", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rejection", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            String EntryDate = SW.SWDateNow().ToString();
            string com = TxtEntryNo.Text;
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count; i++)
            {
                String Approval = Convert.ToString(FlxGrdCustItemMap[i, 2]);

                String ChkApproval = "";

                if (Approval == "True")
                {
                    ChkApproval = "1";
                }
                else
                {
                    ChkApproval = "0";
                }

                DRow = DtData.NewRow();
                DRow["EntryNo"] = com.ToString();
                DRow["ConfidentialFactors"] = Convert.ToString(FlxGrdCustItemMap[i, "ConfidentialFactors"]);
                DRow["Rejection"] = ChkApproval;
                DRow["SlNo"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            //String sChkDefault;
            //if (ChkDefault.Checked == true)
            //{
            //    sChkDefault = "1";
            //}
            //else
            //{
            //    sChkDefault = "0";
            //}

            dt.Rows.Clear();

            dt = BL.InsertAssesmentConFact(com, TxtEntryDt.Text, "", "", "", "", "", "", Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Feasibility");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                // CodeGen();
                //  TxtTermsType.Focus();
                dt = BL.SelectTerms("", "Default", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    //ChkDefault.Enabled = false;
                }
                else
                {
                    //  ChkDefault.Enabled = true;
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }

        private void Txtentry_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EntryNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmIAssesmentConFactors");
            FrmV.ShowDialog(this);

        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "EntryNo":
                    SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_AssesmentConFactors", "EntryNo", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EntryNo":
                    Txtentry.Text = FrmView.listvar;
                    break;
            }
        }

        private void tabfactor_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabfactor.SelectedTab.Text == "Edit")
            {

                if (FlxFactorEdit.Rows.Count > 1)
                {
                    //FlxGrdBatchNo.Rows.Count = 1;
                    //TxtEdBatchNo.Clear();

                    FillGrid();
                }
                else
                {
                    FillGrid();
                }

            }
        }

        private void FillGrid()
        {
            // FlxGrdBatchNo.Rows.Count = 1;

            DataTable dt1 = new DataTable();
            dt1 = BL.SelectProfileAssesmntConFact("", "", "filleditgrid", "");

            if (dt1.Rows.Count > 0)
            {
                FlxFactorEdit.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            else
            {
                FlxFactorEdit.DataSource = dt1;
                FlxFactorEdit.Refresh();
            }

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {



            DataTable DT = new DataTable();
            DT = BL.SelectProfileAssesmntConFact(Txtentry.Text, "", "select", "");

            if (DT.Rows.Count > 0)
            {
                FlxFactorEdit.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxFactorEdit);
                /* for (int i = 0; i < dt1.Rows.Count; i++)
                 {
                     FlxGrdBatchNo.Rows.Add();
                     FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                     FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                     FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                 }*/

            }

        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {

            DataTable DT = new DataTable();
            DT = BL.SelectProfileAssesmntConFact("", "", "Show All", "");

            if (DT.Rows.Count > 0)
            {
                FlxFactorEdit.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxFactorEdit);
            }
            else
            {
                FlxFactorEdit.DataSource = DT;
                FlxFactorEdit.Refresh();
            }



        }

        private void FlxFactorEdit_MouseClick(object sender, MouseEventArgs e)
        {


            if (FlxFactorEdit.MouseRow > 0)
            {
                int selectedRow = FlxFactorEdit.Row;

                if (FlxFactorEdit.ColSel == 4)
                {
                    SW.SetFunctionalrights("Marketing", "Feasibility");
                    StrAction = "Update";
                    SW.SWFormButtonStatus(this, "Update");
                    //TxtTermsType.ReadOnly = true;
                    string sp = (Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    TxtEntryNo.Text = Convert.ToString(FlxFactorEdit[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                    DisplayHeaderTable(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                    DisplayDt(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                    tabfactor.SelectedTab = Add;
                    FlxFactorEdit.Col = 1;
                    //FlxGrdCustItemMap.Col = 2;
                }



            }

        }



        public void DisplayHeaderTable(String EntryNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectProfileAssesmntConFact(EntryNo, "", "SelectHd", "");
            if (dt.Rows.Count > 0)
            {
                TxtEntryNo.Text = dt.Rows[0]["EntryNO"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                // TxtTermsType.Text = dt.Rows[0]["TermsType"].ToString();
                //if (Convert.ToString(dt.Rows[0]["DefaultCheck"]).ToString() == "1")
                //{
                //    ChkDefault.Checked = true;
                //}
                //else
                //{
                //    ChkDefault.Checked = false;
                //}
            }
        }

        public void DisplayDt(String EntryNo)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectProfileAssesmntConFact(EntryNo, "", "selectDt", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, "ConfidentialFactors"] = DT.Rows[i]["ConfidentialFactors"].ToString();
                    if (Convert.ToString(DT.Rows[i]["Rejection"]) == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 2] = true;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 2] = false;
                    }
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void FlxFactorEdit_MouseClick_1(object sender, MouseEventArgs e)
        {


            int selectedRow = FlxFactorEdit.Row;

            if (FlxFactorEdit.ColSel == 3)
            {
                SW.SetFunctionalrights("Marketing", "Feasibility");
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
                //TxtTermsType.ReadOnly = true;
                string sp = (Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                //TxtEntryNo.Text = Convert.ToString(FlxFactorEdit[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                DisplayHeaderTable(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                DisplayDt(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                tabfactor.SelectedTab = Add;
                FlxFactorEdit.Col = 1;
                //FlxGrdCustItemMap.Col = 2;
            }
            if (FlxFactorEdit.ColSel == 4)
            {
                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectProfileAssesmntConFact(Convert.ToString(FlxFactorEdit[selectedRow, 1]), "", "delete", "");
                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(Dt);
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
                    //  SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);

                    FillGrid();

                }





            }



        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Marketing", "Feasibility");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();
               // CodeGen();
                dt = BL.SelectTerms("", "Default", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                  //  ChkDefault.Enabled = false;
                }
                else
                {
                   // ChkDefault.Enabled = true;
                }
            }

        }

        private void FlxFactorEdit_MouseCaptureChanged(object sender, EventArgs e)
        {

        }
    }
}



