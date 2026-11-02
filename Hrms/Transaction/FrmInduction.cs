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
    public partial class FrmInduction : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";

        public FrmInduction()
        {
            InitializeComponent();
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

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    Btnsubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                  //  TxtPreparedBy.Text = MdlAuto.StrUserName;
                    GridInduction.Rows.Count = 1;
                  GridInduction.Rows.Count = 2;
                    SW.SWRowHeaderNocomp1(GridInduction);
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

        private void FrmInduction_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmInduction_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmInduction_Load(object sender, EventArgs e)
        {

            try
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                GridInduction.Rows.Count = 2;
                TxtPrep.Text = MdlAuto.StrUserName;
                //GridInduction.Rows.Count = 3;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void FrmInduction_Activated(object sender, EventArgs e)
        {
            String Temp = "";

            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";

            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void Btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (Btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";

                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(GridInduction))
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
            if (StrAction == "Save")
            {
               CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtEntryNo.Text;  //+ "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Department", typeof(string)));
            DtData.Columns.Add(new DataColumn("Activities", typeof(string)));
            DtData.Columns.Add(new DataColumn("Date", typeof(string)));
            DtData.Columns.Add(new DataColumn("Facilitator", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

           for (int i = 0; i < GridInduction.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Department"] = Convert.ToString(GridInduction[i + 1, 1]);
                DRow["Activities"] = Convert.ToString(GridInduction[i + 1, 2]);
                DRow["Date"] = Convert.ToString(GridInduction[i + 1, 3]);
                DRow["Facilitator"] = Convert.ToString(GridInduction[i + 1, 4]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertInduction(TxtLocationCode.Text,  TxtEntryNo.Text, TxtAccYear.Text, TxtJoinNo.Text,
                Txtcandidate.Text, Textdesignation.Text, IncNo1, SWOT_MFG.MdlAuto.StrUserName, TxtEntryDt.Text,
                FlagType, DtAllocate, TxtJoinDt.Text, TxtDepartment.Text, TxtPrep.Text, TxtApproveBy.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GridInduction.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // FillGrid();
                CodeGen();
               // TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtJoinDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

            try
            {
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }


        }
        protected void CodeGen()
        {
            if (Btnsubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_InductionHT", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_InductionHT where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_InductionHT");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                    {
                        IncNo = 1;
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (FlxGrdBatchNo.Rows.Count > 1)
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
            dt1 = BL.SelectInduction("", "", "filleditgrid", "");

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

        private void textBox8_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmInduction");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        

        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EntryNo":
                        SW.SWComSearch("SELECT distinct A.EntryNo,A.CandidateName FROM Tbl_Inductionht A,Tbl_Inductiondt B where A.EntryNo= B.EntryNo", "EntryNo", "A.EntryNo", "A.CandidateName", this, "where", "Entry No", "Candidate  Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Vendor":
                    //    string strQuery = "Select distinct Code,Name from ViwGateOutward where 1=1 ";
                    //    if (TxtLocationCode.Text != "")
                    //    {
                    //        strQuery += " and LocationCode='" + TxtLocationCode.Text + "'";
                    //    }
                    //    if (CmbType.Text != "" && CmbType.Text != "Select") 
                    //    {
                    //        strQuery += " and GOType='" + CmbType.Text + "'";
                    //    }
                    //    SW.SWComSearch(strQuery, "Vendor", "Code", "Name", this, "where", "Code", "Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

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
                        textBox8.Text = FrmView.listvar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
     {


         DataTable DT = new DataTable();
         DT = BL.SelectInduction(textBox8.Text, "", "select", "");

         if (DT.Rows.Count > 0)
         {
             FlxGrdBatchNo.DataSource = DT;
             SW.SWRowHeaderNocomp(FlxGrdBatchNo);
             /* for (int i = 0; i < dt1.Rows.Count; i++)
              {
                  FlxGrdBatchNo.Rows.Add();
                  FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                  FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                  FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
              }*/

         }

        }

        private void buttonShow_Click(object sender, EventArgs e)
        {

            textBox8.Clear();
            DataTable DT = new DataTable();
            DT = BL.SelectInduction("", "", "Show All", "");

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

        private void FlxGrdBatchNo_Click(object sender, EventArgs e)
        {
         
             int selectedRow = FlxGrdBatchNo.Row;
                  if (FlxGrdBatchNo.ColSel == 3)
                  {
                    
                      SW.SetFunctionalrights("Stores", "Gate Outward");
                      StrAction = "Update";
                      SW.SWFormButtonStatus(this, "Update");                   
                      DisplayHd(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                      DisplayDt(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                      tabControl1.SelectedTab = Add;
                      FlxGrdBatchNo.Col = 1;
                  }
                  else if (FlxGrdBatchNo.ColSel == 4)
                  {
                      if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                      {
                          String StrDeleteErrorResult;
                          DataTable Dt = new DataTable();
                          Dt = BL.SelectInduction(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "delete", "");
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

        private void DisplayHd(String EntryNo)
        {
            DataTable Dt = BL.SelectInduction(EntryNo, "", "SelectHd", "");
            if (Dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtEntryNo.Text = Dt.Rows[0]["EntryNo"].ToString();
                TxtJoinNo.Text = Dt.Rows[0]["JoinNo"].ToString();
                Txtcandidate.Text = Dt.Rows[0]["CandidateName"].ToString();
                Textdesignation.Text = Dt.Rows[0]["Designation"].ToString();
                TxtJoinDt.Text = Convert.ToDateTime(Dt.Rows[0]["JoinDate"]).ToString("dd/MM/yyyy");
                TxtDepartment.Text = Dt.Rows[0]["Department"].ToString();
                TxtPrep.Text = Dt.Rows[0]["PreparedBy"].ToString();
                TxtApproveBy.Text = Dt.Rows[0]["ApprovedBy"].ToString();
      
            }
        }
        private void DisplayDt(String EntryNo)
        {
            GridInduction.Rows.Count = 1;
            DataTable DT = BL.SelectInduction(EntryNo, "", "SelectDt", "");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridInduction.Rows.Add();
                    GridInduction[i + 1, 1] = DT.Rows[i]["Department"].ToString();
                    GridInduction[i + 1, 2] = DT.Rows[i]["Activities"].ToString();
                    GridInduction[i + 1, 3] = DT.Rows[i]["Facilitator"].ToString();
                }
                SW.SWRowHeaderNocomp(GridInduction);

            }
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }





        





    }
}
