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
    public partial class FrmAssesmentConDetails : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        public FrmAssesmentConDetails()
        {
            InitializeComponent();
        }

        private void FrmAssesmentConDetails_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmAssesmentConDetails_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmAssesmentConDetails_Load(object sender, EventArgs e)
        {
            try
            {
                SWRowHeaderNoComp1(GridCon);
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
                if (TxtEmpName.Text=="")
                  {
                      MessageBox.Show("Please Fill The EmployeeName");
                      TxtEmpName.Focus();
                      return;
                     }
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            SW.SWFormButtonStatus(this, StrAction);
            Btnsubmit.Text = "&Submit";
            GridCon.Enabled = true;

            if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                ChangeRecord(StrAction);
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

        private void InsertTable(string FlagType)
       {
        

            if (StrAction == "Save")
            {
                //  CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtEntry.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Factors", typeof(string)));
            DtData.Columns.Add(new DataColumn("Scores", typeof(string)));
            DtData.Columns.Add(new DataColumn("Reason", typeof(string)));
         
         


            for (int i = 0; i < GridCon.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Factors"] = Convert.ToString(GridCon[i + 1, 1]);
                DRow["Scores"] = Convert.ToString(GridCon[i + 1, 2]);
                DRow["Reason"] = Convert.ToString(GridCon[i + 1, 3]);         
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String sChkRecFlag;
            if (chkReady.Checked == true)
            {
                sChkRecFlag = "1";
            }
            else
            {
                sChkRecFlag = "0";
            }
            String sChkRecFlag1;
            if (ChkNow.Checked == true)
            {
                sChkRecFlag1 = "1";
            }
            else
            {
                sChkRecFlag1 = "0";
            }
            String sChkRecFlag2;
            if (Optless.Checked == true)
            {
                sChkRecFlag2 = "1";
            }
            else
            {
                sChkRecFlag2 = "0";
            }
            String sChkRecFlag3;
            if (OptMore.Checked == true)
            {
                sChkRecFlag3 = "1";
            }
            else
            {
                sChkRecFlag3 = "0";
            }

            DtInsert = BL.AssesmntconDetails(TxtEntry.Text, TxtEmpName.Text, Txtdsgntion.Text,
            TxtDep.Text, TxtEntryDt.Text, FlagType, DtAllocate, TxtEmpCode.Text, TxtJoin.Text, TxtReview.Text, TxtWrkDn.Text, TxtImprvd.Text, TxtEmpImprv.Text,
            TxtPerf.Text, sChkRecFlag2, sChkRecFlag3, sChkRecFlag, sChkRecFlag1, TxtRater.Text, TxtDept.Text, TxtRemark.Text, Txtdirector.Text );

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                Btnsubmit.Text = "&Submit";
                SW.SetFunctionalrights("Stores", "Gate Outward");
                SW.SWFormButtonStatus(this, StrAction);

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (FlxGrdBatchNo.Rows.Count > 1)
                {
                    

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
            DataTable dt1 = new DataTable();
            dt1 = BL.Selectasses("", "", "filleditgrid", "");

            if (dt1.Rows.Count > 0)
            {
                FlxGrdBatchNo.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);
            }
            else
            {
                FlxGrdBatchNo.DataSource = dt1;
                FlxGrdBatchNo.Refresh();
            }

        }

        private void button2_Click(object sender, EventArgs e)
        {
            DataTable DT = new DataTable();
            DT = BL.Selectasses(Txtentry1.Text, "", "select", "");

            if (DT.Rows.Count > 0)
            {
                FlxGrdBatchNo.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);
              }
         }

        private void Txtentry1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmAssesmentConDetails");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void GrdEditGateOutwars_MouseClick(object sender, MouseEventArgs e)
        {

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EntryNo":
                        SW.SWComSearch("SELECT distinct A.EntryNo,A.EmployeeName,B.Factors FROM Tbl_AssesmntConDet A,Tbl_AssesmntConDetDt B where A.EntryNo = B.EntryNo", "EntryNo", "A.EntryNo", "B.EmployeeName", this, "where", "Entry No", "Employee Name", "Desc", "Factors", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "EntryNo":
                        Txtentry1.Text = FrmView.listvar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdBatchNo_MouseClick(object sender, MouseEventArgs e)
        {
                    int selectedRow = FlxGrdBatchNo.Row;
                  if (FlxGrdBatchNo.ColSel == 4)
                  {
                    
                      SW.SetFunctionalrights("Stores", "Gate Outward");
                      StrAction = "Update";
                      SW.SWFormButtonStatus(this, "Update");                   
                      DisplayHd(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                      DisplayDt(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                      tabControl1.SelectedTab = tabPage1;
                      FlxGrdBatchNo.Col = 1;

                  }
                  else if (FlxGrdBatchNo.ColSel == 5)
                  {
                      if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                      {
                          String StrDeleteErrorResult;
                          DataTable Dt = new DataTable();
                          Dt = BL.Selectasses(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "delete", "");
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
                       

                      }
                  }

              }


        private void DisplayHd(String EntryNo)
        {
            DataTable Dt = BL.Selectasses(EntryNo, "", "SelectHd", "");
            if (Dt.Rows.Count > 0)
            {
                TxtEntry.Text = Dt.Rows[0]["EntryNo"].ToString();
                TxtEmpName.Text = Dt.Rows[0]["EmployeeName"].ToString();
                Txtdsgntion.Text = Dt.Rows[0]["Designation"].ToString();
                TxtDep.Text = Dt.Rows[0]["Department"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtEmpCode.Text = Dt.Rows[0]["EmployeeCode"].ToString();
                TxtJoin.Text = Convert.ToDateTime(Dt.Rows[0]["DateOfJoin"]).ToString("dd/MM/yyyy");
                TxtReview.Text = Convert.ToDateTime(Dt.Rows[0]["ReviewPeriod"]).ToString("dd/MM/yyyy");
                TxtImprvd.Text = Dt.Rows[0]["AreaToImprv"].ToString();
                TxtEmpImprv.Text = Dt.Rows[0]["EmpImprv"].ToString();
                TxtPerf.Text = Dt.Rows[0]["PerfAnalysis"].ToString();
                TxtRater.Text = Dt.Rows[0]["Rater"].ToString();
                TxtDept.Text = Dt.Rows[0]["Hod"].ToString();
                TxtRemark.Text = Dt.Rows[0]["Remark"].ToString();
                Txtdirector.Text = Dt.Rows[0]["MD"].ToString();
                if (Convert.ToInt32(Dt.Rows[0]["ReadNow"]) == 1)
                {
                    chkReady.Checked = true;
                }
                else
                {
                    chkReady.Checked = false;
                }
                if (Convert.ToInt32(Dt.Rows[0]["PossibleNow"]) == 1)
                {
                    ChkNow.Checked = true;
                }
                else
                {
                    ChkNow.Checked = false;
                }
                if (Dt.Rows[0]["lessThree"].ToString() == "2-3 years")
                {
                    Optless.Checked = true;
                }
                if (Dt.Rows[0]["MoreThree"].ToString() == "more than 3")
                {
                    OptMore.Checked = true;
                }
                TxtWrkDn.Text = Dt.Rows[0]["WorkDone"].ToString();

            }
        }

        private void Optless_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void chkReady_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
                Dtp1.Refresh();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtJoin.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
                Dtp2.Refresh();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Dtp3_ValueChanged(object sender, EventArgs e)
        {

            try
            {
                TxtReview.Text = Convert.ToDateTime(Dtp3.Text).ToString("dd/MM/yyyy");
                Dtp3.Refresh();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void DisplayDt(String EntryNo)
        {
            GridCon.Rows.Count = 1;
            DataTable DT = BL.Selectasses(EntryNo, "", "Selectdt", "");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridCon.Rows.Add();
                    GridCon[i + 1, 1] = DT.Rows[i]["Factors"].ToString();
                    GridCon[i + 1, 2] = DT.Rows[i]["Score"].ToString();
                    GridCon[i + 1, 3] = DT.Rows[i]["Reason"].ToString();
                }
                SW.SWRowHeaderNocomp(GridCon);

            }
        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {

            DataTable DT = new DataTable();
            DT = BL.Selectasses("", "", "Show All", "");

            if (DT.Rows.Count > 0)
            {
                FlxGrdBatchNo.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxGrdBatchNo);
            }
            else
            {
                FlxGrdBatchNo.DataSource = DT;
                FlxGrdBatchNo.Refresh();
            }

        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void TxtReview_TextChanged(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Stores", "Gate Outward");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                GridCon.Rows.Count = 1;
                GridCon.Rows.Count = 2;
                Optless.Checked = false;
                OptMore.Checked = false;
                SW.SWCntrlsClear(this);
            }

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void TxtRemark_TextChanged(object sender, EventArgs e)
        {

        }
        public void SWRowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 1; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        private void TxtEntryDt_TextChanged(object sender, EventArgs e)
        {

        }
    

    }
}
