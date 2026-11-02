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
    public partial class SalaryPay : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        string StrAction, StrErrorResult;
        System.Data.DataTable dt = new System.Data.DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        private int _checkboxCol = 33;

        public SalaryPay()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

       

        private void CmbEmpType_Enter(object sender, System.EventArgs e)
        {

            try
            {
                string StrGradeName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbEmpType.Items.Clear();
                cmd = new SqlCommand("select distinct TypeName from Tbl_EmployeeType", con);
                TheReader = cmd.ExecuteReader();
                CmbEmpType.Items.Clear();
                while (TheReader.Read())
                {
                    StrGradeName = TheReader["TypeName"].ToString();

                    if (StrGradeName != "" && StrGradeName != null)
                    {
                        CmbEmpType.Items.Add(StrGradeName);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void FillGrid()
        {
            GrdSalaryEdit.Rows.Clear();
            dt = BL.SelectSalaryProcessNew("", "", "", "", "", "Fill");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdSalaryEdit.Rows.Add();
                    GrdSalaryEdit.Rows[i].Cells[0].Value = dt.Rows[i]["LocationName"].ToString();
                    GrdSalaryEdit.Rows[i].Cells[1].Value = dt.Rows[i]["SMonth"].ToString();
                    GrdSalaryEdit.Rows[i].Cells[2].Value = dt.Rows[i]["SYear"].ToString();
                    GrdSalaryEdit.Rows[i].Cells[3].Value = dt.Rows[i]["EmpType"].ToString();
                }
            }
        }

        private void SalaryPay_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
              
                SW.SWGridColor(GrdSalaryEdit);
                SW.SWRowHeaderNo(GrdSalaryEdit);
                SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
               
                SW.SetFunctionalrights("HR", "Salary Process New");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                progressBar1.Visible = false;
                BtnSubmit.Text = "&Submit";
                ShowCurrentMonthYear();
                FillGrid();
                dt = BL.SalaryProcessLocation("", "Selectlocation");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    CmbCategory.Items.Add(dt.Rows[i]["LocationCode"].ToString());
                }


             
                CmbCategory.Focus();
                FlxGrdSalaryProcess.Rows.Count = 1;

              
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message);
            }
        }

        private void ShowCurrentMonthYear()
        {
            String sMonth = DateTime.Now.ToString("MM");
            String sYear = DateTime.Now.Year.ToString();
            TxtYear.Text = sYear;
            switch (sMonth)
            {
                case "01":
                    CmbMonth.SelectedIndex = 0;
                    break;
                case "02":
                    CmbMonth.SelectedIndex = 1;
                    break;
                case "03":
                    CmbMonth.SelectedIndex = 2;
                    break;
                case "04":
                    CmbMonth.SelectedIndex = 3;
                    break;
                case "05":
                    CmbMonth.SelectedIndex = 4;
                    break;
                case "06":
                    CmbMonth.SelectedIndex = 5;
                    break;
                case "07":
                    CmbMonth.SelectedIndex = 6;
                    break;
                case "08":
                    CmbMonth.SelectedIndex = 7;
                    break;
                case "09":
                    CmbMonth.SelectedIndex = 8;
                    break;
                case "10":
                    CmbMonth.SelectedIndex = 9;
                    break;
                case "11":
                    CmbMonth.SelectedIndex = 10;
                    break;
                case "12":
                    CmbMonth.SelectedIndex = 11;
                    break;
            }
        }

     

        private void TbCtrlSalaryProcess_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlSalaryProcess.SelectedTab.Text == "Edit")
                {
                    FillGrid();
                    SW.SWCntrlsClear(this);
                    CmbMonth.SelectedIndex = -1;
                    CmbSMonth.SelectedIndex = -1;
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Rows.Count = 2;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        CmbMonth.Enabled = true;
                        CmbCategory.Enabled = true;
                        ShowCurrentMonthYear();
                    }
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
                    if (Convert.ToString(FlxGrdSalaryProcess[1, 1]) != "")
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Employee Code should not be empty", SW.strCompanyName);
                        FlxGrdSalaryProcess.Select(1, 1);
                    }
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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
               
                StrFlagtype = "FInsert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void InsertTable(String Type)
        {
            System.Data.DataTable dt = new System.Data.DataTable();
            System.Data.DataTable DtData = new System.Data.DataTable();
            System.Data.DataTable DtAllocate = new System.Data.DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmpType", typeof(String)));
            DtData.Columns.Add(new DataColumn("LocationName", typeof(String)));
            DtData.Columns.Add(new DataColumn("SMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("SYear", typeof(String)));
            DtData.Columns.Add(new DataColumn("SalaryPayDays", typeof(Double)));
            DtData.Columns.Add(new DataColumn("EmployeeName", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
           

            int MonthNo = CmbMonth.SelectedIndex + 1;
          

            progressBar1.Visible = true;
            progressBar1.Value = 0;
            progressBar1.Maximum = FlxGrdSalaryProcess.Rows.Count + 1;
            for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                progressBar1.Value = i;
                
                     DRow = DtData.NewRow();
                        DRow["EmpType"] = Convert.ToString(CmbEmpType.Text);
                        DRow["LocationName"] = Convert.ToString(CmbCategory.Text);
                        DRow["SMonth"] = Convert.ToString(CmbMonth.Text);
                        DRow["SYear"] = Convert.ToString(TxtYear.Text);
                        DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalaryProcess[i, 1]);
                        DRow["EmployeeName"] = Convert.ToString(FlxGrdSalaryProcess[i, 2]);
                        DRow["SalaryPayDays"] = Convert.ToDouble(FlxGrdSalaryProcess[i, 3]);

                        
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                
            progressBar1.Value = 0;
            progressBar1.Maximum = 100;
            progressBar1.Value = 10;
            dt = BL.SalaryProcessNew(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, Type, DtAllocate, MdlAuto.StrAccYear, CmbEmpType.Text);
            progressBar1.Value = 50;
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
              
                progressBar1.Value = 100;
                progressBar1.Visible = false;
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
                SW.SetFunctionalrights("HR", "Salary Process New");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.Enabled = true;
                CmbCategory.Enabled = true;
                CmbEmpType.SelectedIndex = -1;
                CmbMonth.Focus();
                CmbEmpType.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }

        }

        private void SalaryProcess()
        {
            try
            {
                if (SW.ValidateForm(this))
                {
                    DataTable dt2 = BL.SelectSalaryProcessNew(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, CmbEmpType.Text, "", "Chkrepeat");

                    if (dt2.Rows.Count > 0)
                    {
                        if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                        {
                            MessageBox.Show("Already Processed", SW.strCompanyName);
                            return;
                        }
                    }

                    BtnProcess.Enabled = false;
                    int colcount = 3;
                    FlxGrdSalaryProcess.Rows.Count = 1;
                    FlxGrdSalaryProcess.Cols.Frozen = 2;
                    progressBar1.Visible = true;
                    progressBar1.Value = 0;

                   

                    int MonthNo = CmbMonth.SelectedIndex + 1;
                    string Year = Convert.ToString(TxtYear.Text);
                    string type = "select";
                    System.Data.DataSet DtDataSelect = new System.Data.DataSet();
                    

                    DtDataSelect = BL.SelectSalaryProcessChk(MonthNo.ToString(), Year, MdlAuto.StrAccYear, CmbCategory.Text, CmbEmpType.Text , type);

                   

                    progressBar1.Maximum = DtDataSelect.Tables[0].Rows.Count;
                   
                    if (DtDataSelect.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 1; i <= DtDataSelect.Tables[0].Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Rows.Add();
                            progressBar1.Value = i;
                            FlxGrdSalaryProcess[i, 1] = DtDataSelect.Tables[0].Rows[i - 1]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[i, 2] = DtDataSelect.Tables[0].Rows[i - 1]["EmployeeName"].ToString();
                           
                            progressBar1.Visible = false;
                            FlxGrdSalaryProcess.AutoSizeCols();
                            
                            SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);



                           
                        }
                    }
                    BtnProcess.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                BtnProcess.Enabled = true;
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
       

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            String SalaryProcessA = "";
            SalaryProcessA = SW.SWGet_Name("Flag", "PayrollRules", "Flag", "31days");
            if (SalaryProcessA == "31days")
            {
                //SalaryProcessthirtydays();
            }
            else
            {
                SalaryProcess();

            }
        }

         private void BtnCancel_Click(object sender, EventArgs e)
        {
             try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Salary Process New");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbMonth.Enabled = true;
                    CmbCategory.Enabled = true;
                    CmbEmpType.Enabled = true;
                    FlxGrdSalaryProcess.Clear();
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

        
         private void FlxGrdSalaryProcess_AfterEdit(object sender, RowColEventArgs e)
         {
             try
             {
                 // Validate only SalaryPayDays column (column index 3)
                 if (e.Col == 3 && e.Row > 0)
                 {
                     // Get month & year
                     int year = Convert.ToInt32(TxtYear.Text);
                     int month = CmbMonth.SelectedIndex + 1;

                     int monthDays = DateTime.DaysInMonth(year, month);

                     // Get entered value
                     double enteredDays = 0;

                     if (!double.TryParse(Convert.ToString(FlxGrdSalaryProcess[e.Row, e.Col]), out enteredDays))
                     {
                         MessageBox.Show("Please enter a valid number.",
                                         SW.strCompanyName,
                                         MessageBoxButtons.OK,
                                         MessageBoxIcon.Warning);

                         FlxGrdSalaryProcess[e.Row, e.Col] = 0;
                         FlxGrdSalaryProcess.Select(e.Row, e.Col);
                         return;
                     }

                     // Validation: cannot exceed month days
                     if (enteredDays > monthDays)
                     {


                         MessageBox.Show(
                            "Salary Pay Days cannot exceed "+ monthDays + " for " + CmbMonth.Text + TxtYear.Text,
                             SW.strCompanyName,
                             MessageBoxButtons.OK,
                             MessageBoxIcon.Warning);

                         FlxGrdSalaryProcess[e.Row, e.Col] = monthDays; // or 0 if you prefer
                         FlxGrdSalaryProcess.Select(e.Row, e.Col);
                     }

                     // Optional: no negative values
                     if (enteredDays < 0)
                     {
                         MessageBox.Show(
                             "Salary Pay Days cannot be negative.",
                             SW.strCompanyName,
                             MessageBoxButtons.OK,
                             MessageBoxIcon.Warning);

                         FlxGrdSalaryProcess[e.Row, e.Col] = 0;
                         FlxGrdSalaryProcess.Select(e.Row, e.Col);
                     }
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message);
             }
         }

         private void TbCtrlSalaryProcess_SelectedIndexChanged_1(object sender, EventArgs e)
         {
             try
             {
                 if (TbCtrlSalaryProcess.SelectedTab.Text == "Edit")
                 {
                     FillGrid();
                     SW.SWCntrlsClear(this);
                     CmbMonth.SelectedIndex = -1;
                     CmbSMonth.SelectedIndex = -1;
                     FlxGrdSalaryProcess.Rows.Count = 1;
                     FlxGrdSalaryProcess.Rows.Count = 2;
                     StrAction = "Cancel";
                     SW.SWFormButtonStatus(this, "Cancel");
                 }
                 else
                 {
                     if (StrAction == "Cancel")
                     {
                         StrAction = "Save";
                         CmbMonth.Enabled = true;
                         CmbCategory.Enabled = true;
                         ShowCurrentMonthYear();
                     }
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

         private void CmbSMonth_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (CmbSMonth.Text != "")
                 {
                     con = SW.SwotConnection();
                     con.Open();
                     String StrSql = "";
                     if (TxtSYear.Text == "")
                     {
                        
                         dt = BL.SelectSalaryProcessNew("", "", "", CmbSMonth.Text, "", "TextChanged1");
                     }
                     else
                     {
                       
                         dt = BL.SelectSalaryProcessNew("", "", "", CmbSMonth.Text, TxtSYear.Text, "TextChanged2");
                     }
                     cmd = new SqlCommand(StrSql, con);
                     GrdSalaryEdit.Rows.Clear();
                     if (dt.Rows.Count > 0)
                     {
                         for (int i = 0; i < dt.Rows.Count; i++)
                         {
                             GrdSalaryEdit.Rows.Add();
                             GrdSalaryEdit.Rows[i].Cells[0].Value = dt.Rows[i]["LocationName"].ToString();
                             GrdSalaryEdit.Rows[i].Cells[1].Value = dt.Rows[i]["SMonth"].ToString();
                             GrdSalaryEdit.Rows[i].Cells[2].Value = dt.Rows[i]["SYear"].ToString();
                             GrdSalaryEdit.Rows[i].Cells[3].Value = dt.Rows[i]["EmpType"].ToString();
                         }
                     }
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

         private void BtnShowAll_Click(object sender, EventArgs e)
         {
             try
             {
                 CmbSMonth.SelectedIndex = -1;
                 TxtSYear.Clear();
                 FillGrid();
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtSYear_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 SW.NumbersOnly(TxtSYear.Text, e);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void TxtSYear_Validated(object sender, EventArgs e)
         {
             try
             {
                 if (TxtSYear.Text != "")
                 {
                     if (TxtSYear.Text.Length == 4)
                     {
                         con = SW.SwotConnection();
                         con.Open();
                         String StrSql = "";
                         if (CmbSMonth.Text == "")
                         {
                             
                             dt = BL.SelectSalaryProcessNew("", "", "", "", TxtSYear.Text, "Validated1");
                         }
                         else
                         {
                             
                             dt = BL.SelectSalaryProcessNew("", "", "", CmbSMonth.Text, TxtSYear.Text, "Validated2");
                         }
                         cmd = new SqlCommand(StrSql, con);
                         GrdSalaryEdit.Rows.Clear();
                         if (dt.Rows.Count > 0)
                         {
                             for (int i = 0; i < dt.Rows.Count; i++)
                             {
                                 GrdSalaryEdit.Rows.Add();
                                 GrdSalaryEdit.Rows[i].Cells[0].Value = dt.Rows[i]["LocationName"].ToString();
                                 GrdSalaryEdit.Rows[i].Cells[1].Value = dt.Rows[i]["SMonth"].ToString();
                                 GrdSalaryEdit.Rows[i].Cells[2].Value = dt.Rows[i]["SYear"].ToString();
                                 GrdSalaryEdit.Rows[i].Cells[3].Value = dt.Rows[i]["EmpType"].ToString();
                             }
                         }
                     }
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

         private void SalaryPay_Activated(object sender, EventArgs e)
         {


         }

         private void GrdSalaryEdit_CellContentClick(object sender, DataGridViewCellEventArgs e)
         {
             try
             {
                 if (Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value) != "")
                 {
                     if (GrdSalaryEdit.CurrentCell.ColumnIndex == 4)
                     {
                         SalaryPay_Activated("", e);
                         SW.SetFunctionalrights("HR", "Salary Process New");
                         StrAction = "Update";
                         BtnSubmit.Text = "&Update";
                         CmbCategory.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value);
                         CmbMonth.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[1].Value);
                         TxtYear.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[2].Value);
                         CmbEmpType_Enter("", e);
                         CmbEmpType.Text = Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value);
                         DisplayDtTable(CmbCategory.Text, CmbMonth.Text, TxtYear.Text, "Select");
                         TbCtrlSalaryProcess.SelectedTab = Add;
                         FlxGrdSalaryProcess.Focus();
                         SW.SWFormButtonStatus(this, "Update");
                         CmbMonth.Enabled = false;
                         CmbCategory.Enabled = false;
                         CmbEmpType.Enabled = false;
                     }

                     else if (GrdSalaryEdit.CurrentCell.ColumnIndex == 5)
                     {
                         SalaryPay_Activated("", e);
                         SW.SetFunctionalrights("HR", "Salary Process New");
                        
                         if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                         {
                             String StrDeleteErrorResult;
                             System.Data.DataTable DeleteDtData = new System.Data.DataTable();
                             DeleteDtData = BL.SelectSalaryProcessNew(Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[0].Value), Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[1].Value), Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[2].Value), Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value), "", "Delete");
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
                             FillGrid();
                         }
                     }
                     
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

         public void DisplayDtTable(String Category, String Month, String Year, String Type)
         {
             FlxGrdSalaryProcess.Rows.Count = 1;
             FlxGrdSalaryProcess.Cols.Frozen = 2;

             int colcount = 9;
             FlxGrdSalaryProcess.Rows.Count = 1;
             FlxGrdSalaryProcess.Cols.Frozen = 2;
    



         
             System.Data.DataTable DtDataSelect = new System.Data.DataTable();
             DtDataSelect = BL.SelectSalaryProcessNew(Category, Month, Year, Convert.ToString(GrdSalaryEdit.CurrentRow.Cells[3].Value), "", "SelectDTCheck");



          
             if (DtDataSelect.Rows.Count > 0)
             {
                 int j = 1;
                 for (int i = 1; i <= DtDataSelect.Rows.Count; i++)
                 {
                   
                     FlxGrdSalaryProcess.Rows.Add();
                   ;
                     FlxGrdSalaryProcess[i, 1] = DtDataSelect.Rows[i - 1]["EmployeeCode"].ToString();
                     FlxGrdSalaryProcess[i, 2] = DtDataSelect.Rows[i - 1]["EmployeeName"].ToString();
                     FlxGrdSalaryProcess[i, 3] = DtDataSelect.Rows[i - 1]["SalaryPayDays"];


                    
                     FlxGrdSalaryProcess.AutoSizeCols();
                     SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                 }



             }




         }

      
       

       

     

       
    }
}
