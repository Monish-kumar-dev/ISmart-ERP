using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmInterviewProcess : Form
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
        String FilePath;
        public FrmInterviewProcess()
        {
            InitializeComponent();
        }

        private void FrmInterviewProcess_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmInterviewProcess_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                //GrdFill();
                //SW.SWFormColor(this);
                //TxtLocationCode.Focus();
                //FillGrid();
                CodeGen();

                //StrAction = "Save";
                //SW.SWFormButtonStatus(this, "Save");
                //TxtLocationCode.Focus();

                //FlexGrdNet[0, 0] = "SI.No";
                //FlexGrdNet[1, 0] = "SI.No";
                //FlexGrdNet.Cols[0].AllowMerging = true;
                ////FlexGrdNet.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                ////FlexGrdNet.Rows.Count = 2;
                //FlexGrdNet.Rows.Count = 3;
                //SW.SWRowHeaderNocomp(FGrdEquipG);
                //SW.SWRowHeaderNocomp1(FlexGrdNet);
                //TxtPreparedBy.Text = MdlAuto.StrUserName;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmInterviewProcess_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");

        }

        private void FrmInterviewProcess_Activated(object sender, EventArgs e)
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

        private void groupBox4_Enter(object sender, EventArgs e)
        {

        }

        private void groupBox5_Enter(object sender, EventArgs e)
        {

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
                    if (SW.SWFlxGridValidate(GridProcess))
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
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("Grade", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));


            for (int i = 0; i < GridProcess.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Description"] = Convert.ToString(GridProcess[i + 1, 1]);
                DRow["Grade"] = Convert.ToString(GridProcess[i + 1, 2]);
                DRow["Remarks"] = Convert.ToString(GridProcess[i + 1, 3]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);


            DtInsert = BL.InsertInterviewProcess(TxtLocationCode.Text, com.ToString(),
          TxtCallLetter.Text, TxtCandidate.Text, TxtDate.Text, TxtAddress.Text, TxtPost.Text, TxtBy.Text, TxtPosteAt.Text, TxtRemarks.Text, TxtAccYear.Text, DtAllocate, IncNo1,
           SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
          FlagType);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                SW.SWCntrlsClear(this);
                GridProcess.Rows.Count = 1;
                GridProcess.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                CodeGen();
                //TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void TxtEntryNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void label17_Click(object sender, EventArgs e)
        {

        }

        protected void CodeGen()
        {
            if (Btnsubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_InterviewPrcsHd", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_InterviewPrcsHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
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
        public void SWGetUserLocation(string userName, TextBox locationCode, TextBox locationName)
        {
            SWOTCommon SW = new SWOTCommon();
            SqlDataReader dr;
            SqlConnection vmCon = SW.SwotConnection();
            string _sql = "SELECT A.WorkingLocation, C.LocationName FROM Tbl_EmployeeMaster A INNER JOIN Tbl_LoginDetails B ON A.EmployeeCode = B.EmployeeCode INNER JOIN Tbl_Location C ON A.LocationCode = C.LocationCode AND B.UserName = '" + userName + "'";
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            dr = vmcmd.ExecuteReader();
            while (dr.Read())
            {
                locationCode.Text = (dr["WorkingLocation"]).ToString();
                locationName.Text = Convert.ToString(dr["LocationName"].ToString());
            }
            dr.Close();
            vmCon.Close();

        }

        private void TxtPost_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccYear_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }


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
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    //TxtPreparedBy.Text = MdlAuto.StrUserName;
                    GridProcess.Rows.Count = 1;
                    GridProcess.Rows.Count = 2;
                    SW.SWRowHeaderNocomp1(GridProcess);
                }


            }

        

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EntryNo":
                        SW.SWComSearch("SELECT distinct A.EntryNo,A.Candidate,A.Address FROM Tbl_InterviewPrcsHd A,Tbl_InterviewPrcsDT B where A.EntryNo = B.EntryNo", "EntryNo", "A.EntryNo", "A.Candidate", this, "where", "Entry No", "Candidate", "Desc", "Address", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtEntry1.Text = FrmView.listvar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntry1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmInterviewProcess");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
              if (TabControl1.SelectedTab.Text == "Edit")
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
            dt1 = BL.SelectProcess("", "", "filleditgrid", "");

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

                   private void BtnProcess_Click(object sender, EventArgs e)
                   {


                       DataTable DT = new DataTable();
                       DT = BL.SelectProcess(TxtEntry1.Text, "", "select", "");

                       if (DT.Rows.Count > 0)
                       {
                           FlxGrdBatchNo.DataSource = DT;
                           SW.SWRowHeaderNocomp(FlxGrdBatchNo);
                        

                       }


                   }

                   private void buttonShow_Click(object sender, EventArgs e)
                   {
                       TxtEntry1.Clear();
                       DataTable DT = new DataTable();
                       DT = BL.SelectProcess("", "", "Show All", "");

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
                       if (FlxGrdBatchNo.ColSel == 4)
                       {

                           SW.SetFunctionalrights("Stores", "Gate Outward");
                           StrAction = "Update";
                           SW.SWFormButtonStatus(this, "Update");
                           DisplayHd(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                           DisplayDt(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]));
                           TabControl1.SelectedTab = Add1;
                           FlxGrdBatchNo.Col = 1;
                       }
                       else if (FlxGrdBatchNo.ColSel == 5)
                       {
                           if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                           {
                               String StrDeleteErrorResult;
                               DataTable Dt = new DataTable();
                               Dt = BL.SelectProcess(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "delete", "");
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
                       DataTable Dt = BL.SelectProcess(EntryNo, "", "SelectHd", "");
                       if (Dt.Rows.Count > 0)
                       {
                           TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                           TxtEntryNo.Text = Dt.Rows[0]["EntryNo"].ToString();
                           TxtCallLetter.Text = Dt.Rows[0]["CallLetterNo"].ToString();
                           TxtCandidate.Text = Dt.Rows[0]["CandidateName"].ToString();
                           TxtAddress.Text = Dt.Rows[0]["Address"].ToString();
                           TxtEntryDt.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                           TxtDate.Text = Convert.ToDateTime(Dt.Rows[0]["CallLetterDate"]).ToString("dd/MM/yyyy");
                           TxtBy.Text = Dt.Rows[0]["InterviewBy"].ToString();
                           TxtPost.Text = Dt.Rows[0]["Post"].ToString();
                           TxtPosteAt.Text = Dt.Rows[0]["PostedAt"].ToString();
                           TxtRemarks.Text = Dt.Rows[0]["Recommendation"].ToString();

                       }
                   }

                   private void DisplayDt(String EntryNo)
                   {
                       GridProcess.Rows.Count = 1;
                       DataTable DT = BL.SelectProcess(EntryNo, "", "Selectdt", "");
                       if (DT.Rows.Count > 0)
                       {
                           for (int i = 0; i < DT.Rows.Count; i++)
                           {
                               GridProcess.Rows.Add();
                               GridProcess[i + 1, 1] = DT.Rows[i]["Description"].ToString();
                               GridProcess[i + 1, 2] = DT.Rows[i]["Grade"].ToString();
                               GridProcess[i + 1, 3] = DT.Rows[i]["Remarks"].ToString();
                             
                           }
                           SW.SWRowHeaderNocomp(GridProcess);

                       }
                   }


        }



        }




    











