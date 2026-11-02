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
    public partial class FrmPerformance : Form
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

        public FrmPerformance()
        {
            InitializeComponent();
        }

        private void FlxGrdCustItemMap_Click(object sender, EventArgs e)
        {

        }

        private void FrmPerformance_Load(object sender, EventArgs e)
        {
            try
            {
                Txtprep.Text = MdlAuto.StrUserName;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void FrmPerformance_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmPerformance_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPerformance_Activated(object sender, EventArgs e)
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
                    if (SW.SWFlxGridValidate(FlxGrdCustItemMap))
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

            string com = TxtEntryNo.Text;// + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Factors", typeof(string)));
            DtData.Columns.Add(new DataColumn("Excellent", typeof(string)));
            DtData.Columns.Add(new DataColumn("Good", typeof(string)));
            DtData.Columns.Add(new DataColumn("Average", typeof(string)));
            DtData.Columns.Add(new DataColumn("Poor", typeof(string)));
            String EntryDate = SW.SWDateNow().ToString();
      


            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count ; i++)
            {
                String Approval = Convert.ToString(FlxGrdCustItemMap[i, 2]);
                String ChkApproval = "";
     
                {
                    
                    if (Approval == "True")
                    {
                        ChkApproval = "1";
                    }
                    else
                    {
                        ChkApproval = "0";
                    }
                
                String Approval1 = Convert.ToString(FlxGrdCustItemMap[i, 3]);

                String ChkApproval1 = "";

                if (Approval1 == "True")
                {
                    ChkApproval1 = "1";
                }
                else
                {
                    ChkApproval1 = "0";
                }
                String Approval2 = Convert.ToString(FlxGrdCustItemMap[i, 4]);

                String ChkApproval2 = "";

                if (Approval2 == "True")
                {
                    ChkApproval2 = "1";
                }
                else
                {
                    ChkApproval2 = "0";
                }
                String Approval3 = Convert.ToString(FlxGrdCustItemMap[i, 5]);

                String ChkApproval3 = "";

                if (Approval3 == "True")
                {
                    ChkApproval3 = "1";
                }
                else
                {
                    ChkApproval3 = "0";
                }
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Factors"] = Convert.ToString(FlxGrdCustItemMap[i , "Factors"]);
                DRow["Excellent"] = ChkApproval;
                DRow["Good"] = ChkApproval1;
                DRow["Average"] = ChkApproval2;
                DRow["Poor"] = ChkApproval3;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);


            DtInsert = BL.InsertPerformance(TxtLocationCode.Text,com.ToString(),
          TxtEmp.Text, TxtEmpCode.Text, TxtPost.Text, TxtPeriod.Text, TxtDept.Text, TxtScDays.Text, TxtWrkdays.Text, TxtAvail.Text, TxtLop.Text, DtAllocate, TxtRemarks.Text,
        IncNo1, TxtEntryDt.Text, TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName,Txtprep.Text,TxtApprve.Text,
                 FlagType);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                SW.SWCntrlsClear(this);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                //TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
            }
        protected void CodeGen()
        {
            if (Btnsubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_PerformanceApp", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_PerformanceApp where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_InterviewPrcsHd");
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

        private void tabfactor_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabfactor.SelectedTab.Text == "Edit")
            {

                if (FlxFactorEdit.Rows.Count > 1)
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
            dt1 = BL.SelectPerformance("", "", "filleditgrid", "");

            if (dt1.Rows.Count > 0)
            {
                FlxFactorEdit.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxFactorEdit);
            }
            else
            {
                FlxFactorEdit.DataSource = dt1;
                FlxFactorEdit.Refresh();
            }

        }

        private void Txtentry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmPerformance");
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
                        SW.SWComSearch("SELECT distinct A.EntryNo,A.EmployeeName FROM Tbl_PerformanceApp A,Tbl_PerformanceAppDt B where A.EntryNo = B.EntryNo", "EntryNo", "A.EntryNo", "A.EmployeeName", this, "where", "Entry No", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        Txtentry.Text = FrmView.listvar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {

           DataTable DT = new DataTable();
           DT = BL.SelectPerformance(Txtentry.Text, "", "select", "");

           if (DT.Rows.Count > 0)
               {
                  FlxFactorEdit.DataSource = DT;
                  SW.SWRowHeaderNocomp(FlxFactorEdit);
                        
                      }

                   }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            Txtentry.Clear();
            DataTable DT = new DataTable();
            DT = BL.SelectPerformance("", "", "Show All", "");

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

        private void FlxFactorEdit_Click(object sender, EventArgs e)
        {

            int selectedRow = FlxFactorEdit.Row;
            if (FlxFactorEdit.ColSel == 3)
            {

                SW.SetFunctionalrights("Stores", "Gate Outward");
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
                DisplayHd(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                DisplayDt(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                tabfactor.SelectedTab = Add;
                FlxFactorEdit.Col = 1;
            }
            else if (FlxFactorEdit.ColSel == 4)
            {
                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectPerformance(Convert.ToString(FlxFactorEdit[selectedRow, 1]), "", "delete", "");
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
            DataTable Dt = BL.SelectPerformance(EntryNo, "", "SelectHd", "");
            if (Dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                TxtEntryNo.Text = Dt.Rows[0]["EntryNo"].ToString();
                TxtEmp.Text = Dt.Rows[0]["EmployeeName"].ToString();
                TxtPost.Text = Dt.Rows[0]["Desgination"].ToString();
                TxtDept.Text = Dt.Rows[0]["Department"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtEmpCode.Text = Dt.Rows[0]["EmployeeCode"].ToString();
                TxtPeriod.Text = Dt.Rows[0]["ReviewPeriod"].ToString();
                TxtScDays.Text = Dt.Rows[0]["ScheduledDays"].ToString();
                TxtAvail.Text = Dt.Rows[0]["LeaveAvailed"].ToString();
                TxtWrkdays.Text = Dt.Rows[0]["WorkedDays"].ToString();
                TxtLop.Text = Dt.Rows[0]["LOPleave"].ToString();
                TxtRemarks.Text = Dt.Rows[0]["Remarks"].ToString();
                Txtprep.Text = Dt.Rows[0]["PreparedBy"].ToString();
                TxtApprve.Text = Dt.Rows[0]["ApprovedBy"].ToString();

            }
        }
        private void DisplayDt(String EntryNo)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectPerformance(EntryNo, "", "selectDt", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, "Factors"] = DT.Rows[i]["Factors"].ToString(); 
                 
                    if (Convert.ToString(DT.Rows[i]["Excellent"]) == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 2] = true;
                    }
                      else
                    {
                        FlxGrdCustItemMap[i + 1, 2] = false;
                    }
                    if (Convert.ToString(DT.Rows[i]["Good "]) == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 3] = true;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 3] = false;
                    }
                    if (Convert.ToString(DT.Rows[i]["Average"]) == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 4] = true;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 4] = false;
                    }
                    if (Convert.ToString(DT.Rows[i]["Poor"]) == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 5] = true;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 5] = false;
                    }
                    
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void TxtDept_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);

                SW.SWCntrlsClear(this);
                StrAction = "Save";
                Btnsubmit.Text = "&Submit";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocName);
                CodeGen();
                //TxtPreparedBy.Text = MdlAuto.StrUserName;
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWRowHeaderNocomp1(FlxGrdCustItemMap);
            }

        }


        }
    }

