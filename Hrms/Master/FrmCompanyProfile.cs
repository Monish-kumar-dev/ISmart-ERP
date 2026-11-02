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
    public partial class FrmCompanyProfile : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        int IncNo;
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        public FrmCompanyProfile()
        {
            InitializeComponent();
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void FrmCompanyProfile_Load(object sender, EventArgs e)
        {
            try
            {

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmCompanyProfile_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmCompanyProfile_KeyPress(object sender, KeyPressEventArgs e)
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

        private void Btnsubmit_Click(object sender, EventArgs e)
        {

            if (Btnsubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            SW.SWFormButtonStatus(this, StrAction);
            Btnsubmit.Text = "&Submit";
            GridRelease.Enabled = true;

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
            string com = TxtCustCode.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CompanyCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ContactPerson", typeof(string)));
            DtData.Columns.Add(new DataColumn("Designation", typeof(string)));
            DtData.Columns.Add(new DataColumn("PhoneNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Email", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExtensionNo", typeof(string)));


            for (int i = 0; i < GridRelease.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["CompanyCode"] = Convert.ToString(com);
                DRow["ContactPerson"] = Convert.ToString(GridRelease[i + 1, 1]);
                DRow["Designation"] = Convert.ToString(GridRelease[i + 1, 2]);
                DRow["PhoneNo"] = Convert.ToString(GridRelease[i + 1, 3]);
                DRow["Email"] = Convert.ToString(GridRelease[i + 1, 4]);
                DRow["ExtensionNO"] = Convert.ToString(GridRelease[i + 1, 5]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.CompanyProfl(TxtCustCode.Text, TxtCustCompany.Text, TxtCity.Text,
            TxtState.Text, TxtCountry.Text, FlagType, DtAllocate, TxtPincode.Text, TxtAdd.Text, TxtPhn.Text, TxtFax.Text, TxtMail.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridRelease.Rows.Count = 1;
                GridRelease.Rows.Count = 2;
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



        private void TxtCust1_TextChanged(object sender, EventArgs e)
        {

        }


        private void GrdCmpnyEdit_Click(object sender, EventArgs e)
        {

        }

        private void Grdcmpnyedit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {



            DataTable DT = new DataTable();
            DT = BL.SelectProfile(TxtCust1.Text, TxtCustCompany.Text, "select", TxtAdd.Text);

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



            DataTable DT = new DataTable();
            DT = BL.SelectProfile(TxtCust1.Text, TxtCustCompany.Text, "Show All", TxtAdd.Text);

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

        private void label14_Click(object sender, EventArgs e)
        {

        }

        private void GridRelease_Click(object sender, EventArgs e)
        {

        }

        private void TxtCustCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void Btnsubmit_Click_1(object sender, EventArgs e)
        {

            if (Btnsubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            SW.SWFormButtonStatus(this, StrAction);
            Btnsubmit.Text = "&Submit";
            GridRelease.Enabled = true;

            if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            {
                ChangeRecord(StrAction);
            }

        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Stores", "Gate Outward");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                GridRelease.Rows.Count = 1;
                GridRelease.Rows.Count = 2;
                SW.SWCntrlsClear(this);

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
                    case "CompanyCode":
                        SW.SWComSearch("SELECT distinct A.CompanyCode,B.CompanyCode FROM Tbl_CompanyProfile A,Tbl_CompanyProfileDt B where A.CompanyCode = B.CompanyCode", "CompanyCode", "A.CompanyCode", "B.CompanyName", this, "where", "Company Code", "Company Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                           
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCust1_DoubleClick(object sender, EventArgs e)
        {
             try
            {
                Callsearch("CompanyCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmCompanyProfile");
                FrmV.Show(this);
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
                    case "CompanyCode":
                        TxtCust1.Text = FrmView.listvar;
                        break;                  
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            DataTable DT = new DataTable();
            DT = BL.SelectProfile(TxtCust1.Text, TxtCustCompany.Text, "Show All", TxtAdd.Text);
          //  GrdEditGateOutwars.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
              
                SW.SWRowHeaderNocomp(GridRelease);
            }
        }
        private void DisplayHd(String CompanyCode)
        {
            DataTable Dt = BL.SelectProfile(CompanyCode, "", "SelectHd", "");
            if (Dt.Rows.Count > 0)
            {
                TxtCustCode.Text = Dt.Rows[0]["CompanyCode"].ToString();
                TxtCustCompany.Text = Dt.Rows[0]["CompanyName"].ToString();
                TxtCity.Text = Dt.Rows[0]["city"].ToString();
                TxtState.Text = Dt.Rows[0]["State"].ToString();
                TxtCountry.Text = Dt.Rows[0]["Country"].ToString();
                TxtPincode.Text = Dt.Rows[0]["PinCode"].ToString();
                TxtAdd.Text = Dt.Rows[0]["Address"].ToString();
                TxtPhn.Text = Dt.Rows[0]["Phone"].ToString();
                TxtFax.Text = Dt.Rows[0]["Fax"].ToString();
                TxtMail.Text = Dt.Rows[0]["email"].ToString();

            }
        }

        private void DisplayDt(String CompanyCode)
        {
            GridRelease.Rows.Count = 1;
            DataTable DT = BL.SelectProfile(CompanyCode, "", "Selectdt", "");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridRelease.Rows.Add();
                    GridRelease[i + 1, 1] = DT.Rows[i]["ContactPerson"].ToString();
                    GridRelease[i + 1, 2] = DT.Rows[i]["Designation"].ToString();
                    GridRelease[i + 1, 3] = DT.Rows[i]["PhoneNo"].ToString();
                    GridRelease[i + 1, 4] = DT.Rows[i]["Email"].ToString();
                    GridRelease[i + 1, 5] = DT.Rows[i]["ExtensionNo"].ToString();
            
                }
                SW.SWRowHeaderNocomp(GridRelease);

            }
        }

        private void TabControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TabControl.SelectedTab.Text == "Edit")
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
            dt1 = BL.SelectProfile("", "", "filleditgrid", "");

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

              private void GrdEditGateOutwars_Click(object sender, EventArgs e)
              {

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
                      TabControl.SelectedTab = Add1;
                      FlxGrdBatchNo.Col = 1;
                  }
                  else if (FlxGrdBatchNo.ColSel == 5)
                  {
                      if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                      {
                          String StrDeleteErrorResult;
                          DataTable Dt = new DataTable();
                          Dt = BL.SelectProfile(Convert.ToString(FlxGrdBatchNo[selectedRow, 1]), "", "delete", "");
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
               
                          FlxGrdBatchNo.Refresh();

                          FillGrid1();

                      }
                  }

              }

              private void FlxGrdBatchNo_Click(object sender, EventArgs e)
              {

              }




        }
    }






