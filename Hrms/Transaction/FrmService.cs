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
    public partial class FrmService : Form
    {

        SWOTCommon SW = new SWOTCommon();
        String StrAction, FlagType;
        Blayer BL = new Blayer();
        int IncNo;
        SqlConnection con;
        int _intIncNo;
        DataTable DtInsert = new DataTable();
        public FrmService()
        {
            InitializeComponent();
        }

        private void FrmService_Activated(object sender, EventArgs e)
        {

            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";

        }

        private void FrmService_Load(object sender, EventArgs e)
        {
           // TxtlocCode.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtlocCode.Text);
           // TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationName", TxtLocName.Text);
            TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtPre.Text = MdlAuto.StrUserName;
            
             CodeGen();
        }

        private void FrmService_FormClosing(object sender, FormClosingEventArgs e)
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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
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

        private void textBox7_TextChanged(object sender, EventArgs e)
        {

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
            String IncNo;

            IncNo = TxtEntryNo.Text.Substring(0, 5);


            DtInsert = BL.Serviceltr(TxtEntryNo.Text,TxtEmpName.Text, TxtNo.Text, TxtDate.Text, TxtDesig.Text, Txtdept.Text, TxtDj.Text, TxtDl.Text, TxtAccYear.Text, IncNo, SWOT_MFG.MdlAuto.StrUserName,
                 TxtEntryDt.Text, TxtLeave.Text, TxtConduct.Text, Txtsign.Text, TxtDesignation.Text, TxtPre.Text, TxtApprv.Text,FlagType);

            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
           // BtnSubmit.Text = "&Submit";
            SW.SWCntrlsClear(this);
            FlxGrdBatch.Rows.Count = 1;
            FlxGrdBatch.Rows.Count = 2;
            TxtPre.Text = MdlAuto.StrUserName;

            CodeGen();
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

        private void Dtp3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDl.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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

                if (FlxGrdBatch.Rows.Count > 1)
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
            dt1 = BL.SelectServiceletter("", "", "Fill", "");

            if (dt1.Rows.Count > 0)
            {
                FlxGrdBatch.DataSource = dt1;
                SW.SWRowHeaderNocomp(FlxGrdBatch);
            }
            else
            {
                FlxGrdBatch.DataSource = dt1;
                FlxGrdBatch.Refresh();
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

        private void TxtEntry1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EntryNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmService");
            FrmV.ShowDialog(this);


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
                    //case "Location":
                    //    TxtlocCode.Text = FrmView.listvar;
                    //    TxtLocName.Text = FrmView.ListSubVar;
                    //    break;

                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "EntryNo":
                    SW.SWComSearch("select distinct EntryNo,EmployeeName from Tbl_ServiceCertificate", "EntryNo", "EntryNo", "EmployeeName", this, "", "Entry No", "Employee Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Location":
                    SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;   
            }

        }

        private void Btnget_Click(object sender, EventArgs e)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectServiceletter(TxtEntry1.Text, "", "select", "");

            if (DT.Rows.Count > 0)
            {
                FlxGrdBatch.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxGrdBatch);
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
            DT = BL.SelectServiceletter("", "", "Show All", "");

            if (DT.Rows.Count > 0)
            {
                FlxGrdBatch.DataSource = DT;
                SW.SWRowHeaderNocomp(FlxGrdBatch);
            }
            else
            {
                FlxGrdBatch.DataSource = DT;
                FlxGrdBatch.Refresh();
            }


        }

        private void FlxGrdBatchNoo_MouseClick(object sender, MouseEventArgs e)
        {

            int selectedRow = FlxGrdBatch.Row;

            if (FlxGrdBatch.ColSel == 3)
            {
                SW.SetFunctionalrights("Marketing", "Feasibility");
                StrAction = "Update";
                SW.SWFormButtonStatus(this, "Update");
                string sp = (Convert.ToString(FlxGrdBatch[selectedRow, 1]));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                DisplayHeaderTable(Convert.ToString(FlxGrdBatch[selectedRow, 1]));
                //DisplayDt(Convert.ToString(FlxFactorEdit[selectedRow, 1]));
                tabControl1.SelectedTab = Add;
                FlxGrdBatch.Col = 1;

            }
            if (FlxGrdBatch.ColSel == 4)
            {
                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    String StrDeleteErrorResult;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectServiceletter(Convert.ToString(FlxGrdBatch[selectedRow, 1]), "", "delete", "");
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
            dt = BL.SelectServiceletter(EntryNo, "", "SelectHd", "");
            if (dt.Rows.Count > 0)
            {
                TxtEntryNo.Text = dt.Rows[0]["EntryNO"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtEmpName.Text = dt.Rows[0]["EmployeeName"].ToString();
                TxtNo.Text = dt.Rows[0]["ExitNo"].ToString();
                TxtDate.Text = Convert.ToDateTime(dt.Rows[0]["ExitDate"]).ToString("dd/MM/yyyy");
                TxtDj.Text = Convert.ToDateTime(dt.Rows[0]["DOJDt"]).ToString("dd/MM/yyyy");
                TxtDl.Text = Convert.ToDateTime(dt.Rows[0]["DOLDt"]).ToString("dd/MM/yyyy");
                TxtDesig.Text = dt.Rows[0]["Designation"].ToString();
                Txtdept.Text = dt.Rows[0]["Department"].ToString();
                TxtLeave.Text = dt.Rows[0]["LeavingReason"].ToString();
                TxtConduct.Text = dt.Rows[0]["Conduct"].ToString();
                Txtsign.Text = dt.Rows[0]["Authorisation"].ToString();
                TxtDesignation.Text = dt.Rows[0]["AuthorizorDesignation"].ToString();
                TxtPre.Text = dt.Rows[0]["PreparedBy"].ToString();
                TxtApprv.Text = dt.Rows[0]["ApprovedBy"].ToString();
    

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
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid();
                TxtEntryNo.Focus();
                CodeGen();

            }
        }


        private void FlxGrdBatchNoo_TextChanged(object sender, EventArgs e)
        {
            try
            {

                DataTable dt = new DataTable();
                dt = BL.SelectServiceletter(TxtEntry1.Text, "", "SelectHd", "");
                int row = dt.Rows.Count;

                FlxGrdBatch.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {

                        FlxGrdBatch.Rows.Add();
                        FlxGrdBatch[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                        FlxGrdBatch[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                        //FlxGrdBatchNoo[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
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

        private void TxtDesig_TextChanged(object sender, EventArgs e)
        {

        }

        private void Txtdept_TextChanged(object sender, EventArgs e)
        {

        }

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_ServiceCertificate", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_ServiceCertificate where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_ServiceCertificate");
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

        private void TxtlocCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmService");
            FrmV.ShowDialog(this);


        }

    }

}





