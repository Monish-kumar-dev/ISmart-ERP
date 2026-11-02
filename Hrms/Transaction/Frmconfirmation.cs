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
    public partial class Frmconfirmation : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, FlagType;
        Blayer BL = new Blayer();
        int IncNo;
        int _intIncNo;
        SqlConnection con;
        DataTable DtInsert = new DataTable();
        public Frmconfirmation()
        {
            InitializeComponent();
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtAppDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 

        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void TxtDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtQuantity_TextChanged(object sender, EventArgs e)
        {

        }

        private void Frmconfirmation_Load(object sender, EventArgs e)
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

        private void Frmconfirmation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void Frmconfirmation_FormClosing(object sender, FormClosingEventArgs e)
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
            DtInsert = BL.Confirmation(TxtEntryNo.Text, TxtEmpName.Text, TxtAccYear.Text, TxtAddress.Text, SWOT_MFG.MdlAuto.StrUserName, TxtEntryDt.Text, TxtAppDt.Text, TxtDoJ.Text, FlagType, IncNo);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            SW.SWCntrlsClear(this);
            CodeGen();
          // FlxGrdBatch.Rows.Count = 1;
           // FlxGrdBatchNo.Rows.Count = 2;
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDoJ.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
            dt1 = BL.SelectConletter("", "", "Fill", "");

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
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Frmconfirmation");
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
                    SW.SWComSearch("select distinct EntryNo,EmployeeName from Tbl_Confirmationltr", "EntryNo", "EntryNo", "EmployeeName", this, "", "Entry No", "Employee Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
          
        }

        private void Btnget_Click(object sender, EventArgs e)
        {

          DataTable DT = new DataTable();
          DT = BL.SelectConletter(TxtEntry1.Text, "", "select", "");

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
            DT = BL.SelectConletter("", "", "Show All", "");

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

        private void FlxGrdBatchNo_MouseClick(object sender, MouseEventArgs e)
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
                    Dt = BL.SelectConletter(Convert.ToString(FlxGrdBatch[selectedRow, 1]), "", "delete", "");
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
            dt = BL.SelectConletter(EntryNo, "", "SelectHd", "");
            if (dt.Rows.Count > 0)
            {
                TxtEntryNo.Text = dt.Rows[0]["EntryNO"].ToString();
                TxtEntryDt.Text = Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtEmpName.Text = dt.Rows[0]["EmployeeName"].ToString();
                TxtAddress.Text = dt.Rows[0]["Address"].ToString();
                TxtAppDt.Text = Convert.ToDateTime(dt.Rows[0]["ApplicationDt"]).ToString("dd/MM/yyyy");
                TxtDoJ.Text = Convert.ToDateTime(dt.Rows[0]["DOJ"]).ToString("dd/MM/yyyy");
               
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

             private void TxtDoJ_TextChanged(object sender, EventArgs e)
             {

             }

             protected void CodeGen()
             {
                 if (BtnSubmit.Text == "&Submit")
                 {
                     _intIncNo = SW.SWGetMaxCode("Tbl_Confirmationltr", "IncNo", "", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, "");
                     TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                     TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                     TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                     SqlConnection con;
                     con = SW.SwotConnection();
                     DataSet DS = new DataSet();
                     SqlDataAdapter SDA = new SqlDataAdapter("select Max(IncNo) IncNo from Tbl_Confirmationltr where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                     SDA.Fill(DS, "Tbl_Confirmationltr");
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

