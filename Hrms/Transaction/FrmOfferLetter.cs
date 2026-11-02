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
using C1.Win.C1FlexGrid;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmOfferLetter : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc , ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataRow DRow;
        DataSet Ds = new DataSet();
        string FileExtension = "";
        String UplodeFile = "";
        public FrmOfferLetter()
        {
            InitializeComponent();
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void textBox6_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmOfferLetter_Activated(object sender, EventArgs e)
        {


            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";


        }

        private void FrmOfferLetter_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //  SqlConnection con = SW.SwotConnection();
                    // con.Open();
                    //  SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //  SqlDataReader TheReader = cmd.ExecuteReader();
                    //  TheReader.Close();
                    // con.Close();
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

        private void FrmOfferLetter_Load(object sender, EventArgs e)
        {
            TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            CodeGen();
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

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);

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
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {

                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }



        private void InsertTable(String FlagType)
        {
              CodeGen();
            DataTable DtInsert = new DataTable();
            DtInsert.Rows.Clear();
            String IncNo1;

            IncNo1 = TxtEntryNo.Text.Substring(0, 5);

            DtInsert = BL.ServiceOfferltr(TxtEntryNo.Text, TxtEmpName.Text, TxtNo.Text, TxtDate.Text, TxtAdd.Text, Txtdept.Text, TxtLplace.Text, TxtPst.Text, TxtDj.Text, TxtCode.Text, Txtemp.Text,  TextDesignation.Text,  TxtAccYear.Text, IncNo1, 
              SWOT_MFG.MdlAuto.StrUserName, TxtEntryDt.Text, FlagType);

            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            SW.SWCntrlsClear(this);
            CodeGen();
            FlxGrdltr.Rows.Count = 1;
            FlxGrdltr.Rows.Count = 2;
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDj.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (FlxGrdltr.Rows.Count > 1)
                {
                    //FlxGrdBatchNo.Rows.Count = 1;
                    TxtEntry1.Clear();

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
            dt1 = BL.SelectOffrletter("", "", "Fill", "");

            if (dt1.Rows.Count > 0)
            {
                FlxGrdltr.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdltr);
            }
            else
            {
                FlxGrdltr.DataSource = dt1;
                FlxGrdltr.Refresh();
            }
            /*for (int i = 0; i < dt1.Rows.Count; i++)
            {
                FlxGrdBatchNo.Rows.Add();
                FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
            }
            SW.SWRowHeaderNocomp(FlxGrdBatchNo);*/

        }

        private void TxtEntry1_TextChanged(object sender, EventArgs e)
        {

            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtEntry1.Text != "")
            //        {
            //            DataTable dt = new DataTable();

            //            dt = BL.SelectOffrletter(TxtEntry1.Text, "", "Select", "");
            //            //DS = BL.SelectNPDPartMaster(FrmView.listvar, "", "SelectHd");
            //            int row = dt.Rows.Count;
            //            FlxGrdltr.Rows.Count = 1;
            //            if (row > 0)
            //            {
            //                for (int i = 0; i < row; i++)
            //                {
            //                    FlxGrdltr.Rows.Add();
            //                    FlxGrdltr[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
            //                    FlxGrdltr[i + 1, 2] = dt.Rows[i]["CandidateName"].ToString();
            //                    // FlxGrdltr[i + 1, 3] = DS.Rows[i]["LocationCode"].ToString();
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}




        }

        private void TxtEntry1_DoubleClick(object sender, EventArgs e)
        {


            Callsearch("EntryNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmOfferLetter");
            FrmV.ShowDialog(this);


        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "EntryNo":
                    SW.SWComSearch("select distinct EntryNo,CandidateName from Tbl_OfferLetter", "EntryNo", "EntryNo", "CandidateName", this, "", "Entry No", "Candidate  Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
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

        private void Btnget_Click(object sender, EventArgs e)
        {

            DataTable DT = new DataTable();
            DT = BL.SelectOffrletter(TxtEntry1.Text, "", "select", "");

            if (DT.Rows.Count > 0)
            {
                FlxGrdltr.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxGrdltr);
                /* for (int i = 0; i < dt1.Rows.Count; i++)
                 {
                     FlxGrdBatchNo.Rows.Add();
                     FlxGrdBatchNo[i + 1, 1] = dt1.Rows[i]["BatchNo"].ToString();
                     FlxGrdBatchNo[i + 1, 2] = dt1.Rows[i]["Shift"].ToString();
                     FlxGrdBatchNo[i + 1, 3] = dt1.Rows[i]["ItemCode"].ToString();
                 }*/

            }

        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {

            DataTable DT = new DataTable();
            DT = BL.SelectOffrletter("", "", "Show All", "");

            if (DT.Rows.Count > 0)
            {
                FlxGrdltr.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxGrdltr);
            }
            else
            {
                FlxGrdltr.DataSource = DT;
                FlxGrdltr.Refresh();
            }


        }

        private void FlxGrdltr_Click(object sender, EventArgs e)
        {


            int selectedRow = FlxGrdltr.Row;

            if (FlxGrdltr.ColSel == 3)
            {
                SW.SetFunctionalrights("Marketing", "Feasibility");
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
                string sp = (Convert.ToString(FlxGrdltr[selectedRow, 1]));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                DisplayHeaderTable(Convert.ToString(FlxGrdltr[selectedRow, 1]));
                //DisplayDt(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                tabControl1.SelectedTab = Add;
                FlxGrdltr.Col = 1;

            }
            if (FlxGrdltr.ColSel == 4)
            {
                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectOffrletter(Convert.ToString(FlxGrdltr[selectedRow, 1]), "", "delete", "");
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
        public void DisplayHeaderTable(String EntryNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectOffrletter(EntryNo, "", "SelectHd", "");
            if (dt.Rows.Count > 0)
            {
                TxtEntryNo.Text = dt.Rows[0]["EntryNO"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtEmpName.Text = dt.Rows[0]["CandidateName"].ToString();
                TxtNo.Text = dt.Rows[0]["InterviewNo"].ToString();
                TxtDate.Text = Convert.ToDateTime(dt.Rows[0]["InterviewDate"]).ToString("dd/MM/yyyy");
                TxtDj.Text = Convert.ToDateTime(dt.Rows[0]["DOJ"]).ToString("dd/MM/yyyy");
                TxtAdd.Text = dt.Rows[0]["Address"].ToString();
                Txtdept.Text = dt.Rows[0]["Department"].ToString();
                TxtLplace.Text = dt.Rows[0]["PostedAt"].ToString();
                TxtPst.Text = dt.Rows[0]["Post"].ToString();
                TxtCode.Text = dt.Rows[0]["EmployeeCode"].ToString();
                Txtemp.Text = dt.Rows[0]["EmployeeName"].ToString();
                TextDesignation.Text = dt.Rows[0]["Designation"].ToString();



            }





        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Marketing", "Feasibility");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                // FlxGrdCustItemMap.Rows.Count = 1;
                // FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();
                TxtEntryNo.Focus();
                 CodeGen();

            }




        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }


        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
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

    }
}





    

