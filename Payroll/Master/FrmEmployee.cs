using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmEmployee : Form
    {
        bool isFormLoading = false;
        bool oldWeeklyValue = false;

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc;
        int IncNo;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        String FilePath1 = "";
        String UplodeFile = "";
        string FileExtension = "";
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7;
       

        public FrmEmployee()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }
        public void FillGrdPayelement()
        {

            GrdPayElementMap.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            //SelectDtData = BL.SelectPayElementMapping("10001", CmbMonth.Text, TxtYear.Text, "Employee", 0);
            SelectDtData = BL.SelectPayElementMapping("", "", "", "Employee", 0);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    GrdPayElementMap.Rows.Add();
                    GrdPayElementMap.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["PayElement"].ToString();
                    GrdPayElementMap.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", SelectDtData.Rows[i]["PayElement"].ToString());
                    GrdPayElementMap.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["AmountType"].ToString();
                   // GrdPayElementMap.Rows[i].Cells[3].Value = "0.00";// SelectDtData.Rows[i]["Amount"].ToString();

                    string maxRevNo = "";
                    DataTable dtMaxRev = new DataTable();
                    dtMaxRev = BL.SelectEmployeeMaster(TxtEmployeeCode.Text, "", "MaxRevPayEls"); 
                    if (dtMaxRev.Rows.Count > 0)
                    {
                         maxRevNo = dtMaxRev.Rows[0]["RevisionNo"].ToString();
                    }
                    string amounts;
                    amounts = SW.SWGet_NameThree("Amount", "Tbl_PayElementMapRev", "ElementCode", Convert.ToString(GrdPayElementMap.Rows[i].Cells[0].Value), "EmployeeCode", TxtEmployeeCode.Text, "RevisionNo", maxRevNo); //Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value));
                    if (amounts == "")
                    {
                        GrdPayElementMap.Rows[i].Cells[3].Value = 0.00;
                    }
                    else
                    {

                        GrdPayElementMap.Rows[i].Cells[3].Value = Convert.ToDouble(amounts); ;
                    }
                    GrdPayElementMap.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["MonthlyDaily"].ToString();
                    GrdPayElementMap.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["DaysWorked"].ToString();
                   // GrdPayElementMap.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["Applicaple"].ToString();
                    //String Chk = SelectDtData.Rows[i]["Revised"].ToString();
                    //if (Chk == "0")
                    //{
                    //    GrdPayElementMap.Rows[i].Cells[7].Value = false;
                    //}
                    //else if (Chk == "1")
                    //{
                    //    GrdPayElementMap.Rows[i].Cells[7].Value = true;
                    //}
                    //GrdPayElementMap.Rows[i].Cells[8].Value = "0.00";// SelectDtData.Rows[i]["PreAmount"].ToString();
                    //TxtRevisionNo.Text = SelectDtData.Rows[i]["RevisionNo"].ToString();
                    //if (SelectDtData.Rows[i]["RevisionDate"].ToString() == "")
                    //{
                    //    TxtRevisionDate.Text = "";
                    //}
                    //else
                    //{
                    //    TxtRevisionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RevisionDate"].ToString()).ToString("dd/MM/yyyy");
                    //}
                    //if (TxtRevisionNo.Text == "0")
                    //{
                    //    TxtRevisionDate.Text = "";
                    //}
                }
                ChkRevision.Visible = true;
            }
        }
        private void LoadEmployeeData()
        {
            if (GrdEmployee.CurrentRow == null)
                return;

            isFormLoading = true;

            DataTable SelectDtData = BL.SelectEmployeeMaster(
                Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value),
                Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value),
                "SelectRevision"
            );

            if (SelectDtData.Rows.Count > 0)
            {
                int weeklyFromDB = Convert.ToInt32(SelectDtData.Rows[0]["Weekly"]);
                oldWeeklyValue = (weeklyFromDB == 1);
                CheckWeekly.Checked = oldWeeklyValue;
            }

            isFormLoading = false;

            // 🔥 IMPORTANT: data bind mudincha apram dhaan event attach
            CheckWeekly.CheckedChanged += CheckWeekly_CheckedChanged;
        }


        private void FrmEmployee_Load(object sender, EventArgs e)
        {
            try
            {

                if (ChkOt.Checked == true)
                {
                  CheckWeekly.Visible = true;
                }
                else
                {
                  CheckWeekly.Visible = false;
                }


                SW.SWFormColor(this);
                SW.SWGridColor(GrdEmployee);
                SW.SWRowHeaderNo(GrdEmployee);
                SW.SWGridColor(GrdRelations);
                SW.SWRowHeaderNo(GrdRelations);
                SW.SWGridColor(GrdQualification);
                SW.SWRowHeaderNo(GrdQualification);
                SW.SWGridColor(GrdExperience);
                SW.SWRowHeaderNo(GrdExperience);
                SW.SWGridColor(GrdPayElementMap);
                SW.SWRowHeaderNo(GrdPayElementMap);

                SW.SWRowHeaderNo(GrdProgramCert);
                SW.SWGridColor(GrdProgramCert);

                groupBox4.Visible = true;
                LblDateOfResign.Visible = true;
                TxtDateOfResign.Visible = true;
                DTP1.Visible = Visible = true;
                //lblOTRate.Visible = true;
                //TxtOTRate.Visible = true;
                ChkRevision.Visible = true;
                LblRevisionNo.Visible = true;
                TxtRevisionNo.Visible = true;
                LblDateOfRevision.Visible = true;
                LblDateOfResign.Enabled = false;
                TxtDateOfResign.Enabled = false;
                DTP1.Enabled = false;
                TxtPFNo.Enabled = false;
                txtESINo.Enabled = false;
                TxtRevDate.Visible = true;
                if (BtnSubmit . Text == "&Submit")
                {
                    ChkRevision.Enabled = false;
                    LblRevisionNo.Enabled = false;
                    TxtRevisionNo.Enabled = false;
                    LblDateOfRevision.Enabled = false;
                    TxtRevDate.Enabled = false;
                }
                if (CmbType.Text == "Contract")
                {
                    TxtVendorCode.Enabled = true;
                    TxtCtCode.Enabled = true;
                    TxtVendorName.Enabled = true;
                }
                else
                {
                    TxtVendorCode.Enabled = false;
                    TxtCtCode.Enabled = false;
                    TxtVendorName.Enabled = false;
                }
                DTP4.Enabled = true;
                ChkOt.Visible = true;
                SW.SetFunctionalrights("HR", "Employee");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectEmployeeMaster("","", "EmpNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtEmployeeName, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "PFNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtPFNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "IDNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtIDCardNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "BankNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtBankName, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "ESINoAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtESINo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "SwapCardNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtSwapCardNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "SalAccNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtSalaryACNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("","", "IDProfNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtIDProfNo, DtSelect);
                //*****//
                CmbWorkingStatus.Text = "Active";
                CmbFatherHusband.SelectedIndex = 0;
                //FillGrid();
                TxtInterviewDate.Visible = true;
                TxtEmployeeName.Focus();
                FillGrdPayelement();
                AutoEmployeeCode();

                //txtCostCenter.Text = "YOUNGSHIN";
                //TxtWorkingName.Text = "YOUNGSHIN";
               
                DtData7.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocUpload", typeof(String)));

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
           
        }

     

        private void FrmEmployee_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmEmployee_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Employee");
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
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

        public void Callsearch(string _strOpt)
        {            
            String StrSql, Where = "Where";
            switch (_strOpt)
            {                     
                case "EmployeeMaster":
                    if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and DepartmentCode='" + TxtSDepartmentCode.Text + "' and EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and DepartmentCode='" + TxtSDepartmentCode.Text + "' and EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "'and DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "'and DepartmentCode='" + TxtSDepartmentCode.Text + "' And WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' And WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where EmployeeCategory='" + CmbSCategory.Text + "' ";
                        }
                        else
                        {
                           // StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where EmployeeCategory='" + CmbSCategory.Text + "'  And WorkingStatus='Active'";
                            StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,b.DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where EmployeeCategory='" + CmbSCategory.Text + "'  And WorkingStatus='Active' and a.DesignationCode=b.DesignationCode";
                        
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "' And WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "'and EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "'and EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                        }
                    }
                    else
                    {
                        if (ChkResign.Checked == true)
                        {
                            //StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev";
                            //Where = "";

                            StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,b.DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where WorkingStatus!='Active' and a.DesignationCode=b.DesignationCode";
                            
                        }
                        else
                        {
                           // StrSql = "Select Distinct EmployeeCode,EmployeeName,SwapCardNo From Tbl_EmployeeMasterRev Where WorkingStatus='Active'";
                            StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,b.DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where WorkingStatus='Active' and a.DesignationCode=b.DesignationCode";
                            
                        }
                    }
                    //SW.SWComSearch(StrSql, "EmployeeMaster", "EmployeeCode", "EmployeeName", this, "" + Where + "", "Employee Code", "Employee Name", "Asc", "SwapCardNo", "Swap Card No", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch(StrSql, "EmployeeMaster", "SwapCardNo", "EmployeeName", this, "" + Where + "", "Employee Code", "Employee Name", "Asc", "DesignationName", "Designation Name", "", "", "", "", "", "", "", "", "", 0, "");
                  
                    break;

                case "CostCenter":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "CostCenter", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");                    
                    break;

                case "WorkingLocation":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "WorkingLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Vendor":
                    SW.SWComSearch("select distinct ContractCode,VendorCode,VendorName from Tbl_ContractWorker", "Vendor", "ContractCode", "VendorCode", this, "", "Contract Code", "Vendor Code", "Asc", "VendorName", "Contract Name", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "Vendor1":
                    SW.SWComSearch("select distinct VendorCode,VendorName from Tbl_ContractWorker a,tbl_employeemaster b  where a.ContractCode=b.ContractCode", "Vendor1", "VendorCode", "VendorName", this, "", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                    
                case "Power":
                    SW.SWComSearch("select distinct ProgramCode,ProgramName from Tbl_ProgramMater", "Power", "ProgramCode", "ProgramName", this, "", "Program Code", "Program Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                   break;

                case "EmpSkill":
                   SW.SWComSearch("select distinct VendorCode,VendorName,SkillParticulars,Rate from Tbl_ContRateCard where VendorCode='" + TxtVendorCode.Text + "' ", "EmpSkill", "VendorCode", "VendorName", this, "", "Vendor Code ", "Vendor Name ", "Asc", "SkillParticulars", "SkillParticulars", "Rate", "Rate", "", "", "", "", "", "", "", 0, "");
                   break;
                case "DepartmentMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {
                        SW.SWComSearch("select distinct DepartmentCode,DepartmentName from Tbl_DepartmentMaster", "DepartmentMaster", "DepartmentCode", "DepartmentName", this, "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        //if (TxtSDepartmentCode.Text != "" && TxtSDesignationCode.Text != "" && CmbCategory.Text != "")
                        //{
                        //    StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.DesignationCode='" + TxtSDesignationCode.Text + "'";
                        //}
                        //else if (TxtSDepartmentCode.Text != "" && TxtSDesignationCode.Text == "" && CmbCategory.Text != "")
                        //{
                        //    StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        //}
                        //else if (TxtSDepartmentCode.Text != "" && TxtSDesignationCode.Text == "" && CmbCategory.Text == "")
                        //{
                        //    StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        //}
                        //else if (TxtSDepartmentCode.Text == "" && TxtSDesignationCode.Text != "" && CmbCategory.Text == "")
                        //{
                        //    StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        //}
                        //else if (TxtSDepartmentCode.Text == "" && TxtSDesignationCode.Text != "" && CmbCategory.Text != "")
                        //{
                        //    StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        //}
                        //else if (TxtSDepartmentCode.Text == "" && TxtSDesignationCode.Text != "")
                        //{
                        //    StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode and A.DesignationCode='" + TxtSDesignationCode.Text + "'";
                        //}
                        if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text == "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text == "" && CmbSCategory.Text == "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text == "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text == "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text == "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' ";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DepartmentCode,DepartmentName From Tbl_EmployeeMasterRev a,Tbl_DepartmentMaster b Where a.DepartmentCode=b.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode";
                            }
                            else
                            {
                                StrSql = "Select Distinct A.DepartmentCode,B.DepartmentName From Tbl_EmployeeMasterRev A,Tbl_DepartmentMaster B Where A.DepartmentCode=B.DepartmentCode And WorkingStatus='Active'";
                            }
                        }
                        SW.SWComSearch(StrSql, "DepartmentMaster", "A.DepartmentCode", "B.DepartmentName", this, "" + Where + "", "Department Code", "Department Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "DesignationMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {
                        SW.SWComSearch("select distinct DesignationCode,DesignationName from Tbl_DesignationMaster Where DepartmentCode='" + TxtDepartmentCode.Text + "'", "DesignationMaster", "DesignationCode", "DesignationName", this, "Where", "Designation Code", "Designation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {
                        if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text == "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' ";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            }
                            else
                            {
                                StrSql = "Select Distinct a.DesignationCode,DesignationName From Tbl_EmployeeMasterRev a,Tbl_DesignationMaster b Where a.DesignationCode=b.DesignationCode and and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCategory='" + CmbSCategory.Text + "' And WorkingStatus='Active'";
                            }
                        }
                        //if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "")
                        //{
                        //    StrSql = "Select Distinct A.DesignationCode,B.DesignationName From Tbl_EmployeeMasterRev A,Tbl_DesignationMaster B Where A.DesignationCode=B.DesignationCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        //}
                        //else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "")
                        //{
                        //    StrSql = "Select Distinct A.DesignationCode,B.DesignationName From Tbl_EmployeeMasterRev A,Tbl_DesignationMaster B Where A.DesignationCode=B.DesignationCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        //}
                        //else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "")
                        //{
                        //    StrSql = "Select Distinct A.DesignationCode,B.DesignationName From Tbl_EmployeeMasterRev A,Tbl_DesignationMaster B Where A.DesignationCode=B.DesignationCode and A.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        //}
                        else
                        {
                            if (ChkResign.Checked == true)
                            {
                                StrSql = "Select Distinct A.DesignationCode,B.DesignationName From Tbl_EmployeeMasterRev A,Tbl_DesignationMaster B Where A.DesignationCode=B.DesignationCode";
                            }
                            else
                            {
                                StrSql = "Select Distinct A.DesignationCode,B.DesignationName From Tbl_EmployeeMasterRev A,Tbl_DesignationMaster B Where A.DesignationCode=B.DesignationCode And WorkingStatus='Active'";
                            }
                        }
                        SW.SWComSearch(StrSql, "DesignationMaster", "A.DesignationCode", "B.DesignationName", this, "" + Where + "", "Designation Code", "Designation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "Element":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster", "Element", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Shift":
                    SW.SWComSearch("SELECT distinct ShiftCode,ShiftName, substring(CONVERT (VARCHAR,StartTime, 108),0,6) ,substring(CONVERT (VARCHAR,EndTime, 108),0,6),substring(CONVERT (VARCHAR,TotalWorkingTime, 108),0,6) from Tbl_Shift","Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "StartTime", "Start Time", "EndTime", "End Time", "TotalHrs", "Total Hrs", "", "", "", "", "", 0, "");
                  //  SW.SWComSearch("SELECT distinct ShiftCode,ShiftName, substring(CONVERT (VARCHAR,StartTime, 108),0,6) ,substring(CONVERT (VARCHAR,EndTime, 108),0,6),substring(CONVERT (VARCHAR,TotalHrs, 108),0,6) from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "StartTime", "Start Time", "EndTime", "End Time", "TotalHrs", "Total Hrs", "", "", "", "", "", 0, "");
                    break;

                case "BussinessVertical":
                    SW.SWComSearch("select distinct BusinessVerticalCode,BusinessVerticalName from Tbl_businessVertical", "BussinessVertical", "BusinessVerticalCode", "BusinessVerticalName", this, "", "Business Vertical Code", "Business Vertical Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ReportTo":
                  //  String Dept = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbDepartment.Text);
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster where  EmployeeCode<> '" + TxtEmployeeCode.Text + "'  ", "ReportTo", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //  SW.SWComSearch("SELECT distinct ShiftCode,ShiftName, substring(CONVERT (VARCHAR,StartTime, 108),0,6) ,substring(CONVERT (VARCHAR,EndTime, 108),0,6),substring(CONVERT (VARCHAR,TotalHrs, 108),0,6) from Tbl_Shift", "Shift", "ShiftCode", "ShiftName", this, "", "Shift Code", "Shift Name", "Asc", "StartTime", "Start Time", "EndTime", "End Time", "TotalHrs", "Total Hrs", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Vendor":
                    TxtCtCode.Text = FrmView.listvar;
                    TxtVendorCode.Text = FrmView.ListSubVar;
                    TxtVendorName.Text = FrmView.ListSubVar1;
                    AutoEmployeeCode();
                    break;
                case "Vendor1":
                    TextVendorCode.Text = FrmView.listvar;
                    TextVendorName.Text = FrmView.ListSubVar;

                    VendorDetails();


                    break;

                case "EmployeeMaster": 
                    //TxtSEmployeeCode.Text = FrmView.listvar;
                    TxtSEmployeeCode.Text = FrmView.listvar;
                    TxtSEmployeeName.Text = FrmView.ListSubVar;
                    break;


                 case "EmpSkill":
                    TxtEmpSkill.Text = FrmView.ListSubVar1;
                    //TxtSEmployeeName.Text = FrmView.ListSubVar;
                    break;

                case "DepartmentMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {

                    }
                    else
                    {
                        TxtSDepartmentCode.Text = FrmView.listvar;
                        TxtSDepartmentName.Text = FrmView.ListSubVar;
                    }
                    break;

                case "DesignationMaster":
                    if (TbCtrlEmployee.SelectedTab.Text == "Add")
                    {
                        TxtDesignationCode.Text = FrmView.listvar;
                        TxtDesignationName.Text = FrmView.ListSubVar;
                        TxtDepartmentCode.Focus();
                    }
                    else
                    {
                        TxtSDesignationCode.Text = FrmView.listvar;
                        TxtSDesignationName.Text = FrmView.ListSubVar;
                    }
                    break;

                case "Power":

                    // int CurRow1 = GrdGrnSumm.RowSel;
                    // if (SW.SWFlexGridCheckReapted(GrdGrnSumm, FrmView.listvar, 1))
                    //{
                    //    GrdGrnSumm[CurRow1, 1] = FrmView.listvar;
                    //    GrdGrnSumm[CurRow1, 2] = FrmView.ListSubVar;
                       
                    //}
                    //else
                    //{
                    //    MessageBox.Show("This Program Code Already Exist", SW.strCompanyName);
                    //}
                    //        SW.SWRowHeaderNocomp(GrdGrnSumm);


                    int RowCount1 = GrdProgramCert.RowCount;
                    if ((GrdProgramCert.CurrentCell.RowIndex + 1) == RowCount1)
                    {
                        if (SW.SWGridCheckReapted(GrdProgramCert, FrmView.listvar, 0))
                        {
                            RowCount1 = GrdProgramCert.RowCount;
                            GrdProgramCert.Rows.Add();
                            GrdProgramCert.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                            GrdProgramCert.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;

                            
                        }
                        else
                        {
                            MessageBox.Show("Program Code Already Exist", SW.strCompanyName);
                        }
                    }

                    break;

                case "CostCenter":
                    TxtCode.Text = FrmView.listvar;   
                    txtCostCenter.Text = FrmView.ListSubVar;
                    break;

                case "WorkingLocation":
                    TxtWorkingCode.Text = FrmView.listvar;
                    TxtWorkingName.Text = FrmView.ListSubVar;
                    break;

                case "Element":
                    int RowCount = GrdPayElementMap.RowCount;
                    if ((GrdPayElementMap.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdPayElementMap, FrmView.listvar, 0))
                        {
                            RowCount = GrdPayElementMap.RowCount;
                            GrdPayElementMap.Rows.Add();
                            GrdPayElementMap.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdPayElementMap.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdPayElementMap.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdPayElementMap.CurrentCell = GrdPayElementMap.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Element Code Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdPayElementMap, FrmView.listvar, 0))
                        {
                            RowCount = GrdPayElementMap.RowCount;
                            GrdPayElementMap.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdPayElementMap.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdPayElementMap.CurrentRow.Cells[2].Selected = true;
                            GrdPayElementMap.CurrentCell = GrdPayElementMap.CurrentRow.Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Element Code Already Exist", SW.strCompanyName);
                        }
                    }
                    break;
                case "Shift":
                    TxtShiftCode.Text = FrmView.listvar;
                    TxtShiftName.Text = FrmView.ListSubVar;
                    TxtStartTime.Text = FrmView.ListSubVar1;
                    TxtEndTime.Text = FrmView.ListSubVar2;
                    TxtWorkingHours.Text = FrmView.ListSubVar3;
                    break;
                case "BussinessVertical":
                    TxtBussine.Text = FrmView.ListSubVar;
                    break;
                case "ReportTo":
                    TxtReportTo.Text = FrmView.listvar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertEmployee(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                int intMaxRevNo = SW.SWGetMaxValue("Tbl_EmployeeMasterRev", "RevisionNo", TxtEmployeeCode.Text, "EmployeeCode","" , "");
                if (ChkRevision.Checked==true)
                {
                    StrFlagtype = "Update";
                    InsertEmployee(StrFlagtype);
                }
                else if (intMaxRevNo == Convert.ToInt16(TxtRevisionNo.Text))
                {
                    StrFlagtype = "Update";
                    InsertEmployee(StrFlagtype);
                }
                else
                {
                    MessageBox.Show("Update only final revised Employee", SW.strCompanyName);
                }
            }
        }

        private void InsertEmployee(String Type)
        {
            if (StrAction == "Save")
            {
               // CodeGen();
              // AutoEmployeeCode();
            }
            DataTable dt = new DataTable();
            DataTable DataEmpRelation = new DataTable();
            DataTable DataEmpQual = new DataTable();
            DataTable DataEmpExp = new DataTable();
            DataTable DataEmpProgram = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DataAllocate1 = new DataTable();
            DataTable DataAllocate2 = new DataTable();
            DataTable DataAllocate3 = new DataTable();
            DataTable DataAllocate4 = new DataTable();
            DataTable DataAllocate5 = new DataTable();
            string com = TxtEmployeeCode.Text;
            DataRow Datarow = null;
            DataRow Datarow1 = null;
            DataRow Datarow2 = null;
            DataRow Datarow3 = null;
            DataRow Datarow5 = null;

            DataEmpRelation.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DataEmpRelation.Columns.Add(new DataColumn("RelationType", typeof(string)));
            DataEmpRelation.Columns.Add(new DataColumn("RelationName", typeof(string)));
            DataEmpRelation.Columns.Add(new DataColumn("Dob", typeof(string)));
            DataEmpRelation.Columns.Add(new DataColumn("Age", typeof(int)));
            DataEmpRelation.Columns.Add(new DataColumn("ContactNo", typeof(string)));
            DataEmpRelation.Columns.Add(new DataColumn("EmercencyContact", typeof(string)));
            DataEmpRelation.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataEmpQual.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DataEmpQual.Columns.Add(new DataColumn("Qualification", typeof(string)));
            DataEmpQual.Columns.Add(new DataColumn("University", typeof(string)));
            DataEmpQual.Columns.Add(new DataColumn("Institution", typeof(string)));
            DataEmpQual.Columns.Add(new DataColumn("YearOfPasing", typeof(int)));
            DataEmpQual.Columns.Add(new DataColumn("Per", typeof(string)));
            DataEmpQual.Columns.Add(new DataColumn("SlNo", typeof(int)));


            DataEmpProgram.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DataEmpProgram.Columns.Add(new DataColumn("ProgramCode", typeof(string)));
            DataEmpProgram.Columns.Add(new DataColumn("ProgramName", typeof(string)));
            DataEmpProgram.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DataEmpExp.Columns.Add(new DataColumn("EmployeeCode", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("Desgination", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("Experience", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("ExpYear", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("FromDate", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("ToDate", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("ExpMonth", typeof(string)));
            DataEmpExp.Columns.Add(new DataColumn("SlNo", typeof(int)));

            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            //DtData.Columns.Add(new DataColumn("ElementName", typeof(String)));
            DtData.Columns.Add(new DataColumn("PercentageOrAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthOrDaily", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalOrWorkedDays", typeof(String)));
            DtData.Columns.Add(new DataColumn("Revised", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevisionNo", typeof(Double)));
            DtData.Columns.Add(new DataColumn("PreAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));


            int RevisionNo = 0;
            if (TxtRevNo.Text == "")
            {
                RevisionNo = 0;
            }
            else
            {
                RevisionNo = Convert.ToInt16(TxtRevisionNo.Text);
            }

            for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
            {
                Datarow3 = DtData.NewRow();
                Datarow3["EmployeeCode"] = Convert.ToString(com);             
                Datarow3["ElementCode"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[0].Value);
                //Datarow3["ElementName"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[1].Value);
                Datarow3["PercentageOrAmount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[2].Value);
                Datarow3["Amount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[3].Value);
                Datarow3["MonthOrDaily"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[4].Value);
                Datarow3["TotalOrWorkedDays"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[5].Value);
                bool Approved = Convert.ToBoolean(GrdPayElementMap.Rows[i].Cells[7].Value);
                if (Approved)
                {
                    Datarow3["Revised"] = 1;
                }
                else
                {
                    Datarow3["Revised"] = 0;
                }
                if (GrdPayElementMap.Rows[i].Cells[8].Value == null)
                {
                    Datarow3["PreAmount"] = "0.00";
                }
                else
                {
                    Datarow3["PreAmount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[8].Value);
                }
                Datarow3["RevisionNo"] = RevisionNo;

                Datarow3["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(Datarow3);
                DataAllocate4 = DtData;
            }
            //int RevisionFlag;
            //RevisionFlag = 0;
            //if (ChkRevision.Checked == true)
            //{
            //    RevisionFlag = 1;
            //}
            //else
            //    RevisionFlag = 0;

            
            for (int i = 0; i < GrdRelations.Rows.Count - 1; i++)
            {
                String EmercencyContact = Convert.ToString(GrdRelations.Rows[i].Cells[5].Value);
                String ChkEmerencyContact;
                if (EmercencyContact == "True")
                {
                    ChkEmerencyContact = "1";
                }
                else
                {
                    ChkEmerencyContact = "0";
                }

                Datarow = DataEmpRelation.NewRow();
                Datarow["EmployeeCode"] = TxtEmployeeCode.Text;
                Datarow["RelationType"] = GrdRelations.Rows[i].Cells[0].Value;
                Datarow["RelationName"] = GrdRelations.Rows[i].Cells[1].Value;
                Datarow["Dob"] = GrdRelations.Rows[i].Cells[2].Value;
                Datarow["Age"] = GrdRelations.Rows[i].Cells[3].Value;
                 Datarow["ContactNo"] = GrdRelations.Rows[i].Cells[4].Value;
                Datarow["EmercencyContact"] = ChkEmerencyContact;
                Datarow["SlNo"] = i + 1;
                DataEmpRelation.Rows.Add(Datarow);
                DataAllocate1 = DataEmpRelation;
            }

            for (int i = 0; i < GrdQualification.Rows.Count - 1; i++)
            {
                Datarow1 = DataEmpQual.NewRow();
                Datarow1["EmployeeCode"] = TxtEmployeeCode.Text;
                Datarow1["Qualification"] = GrdQualification.Rows[i].Cells[0].Value;
                Datarow1["University"] = GrdQualification.Rows[i].Cells[1].Value;
                Datarow1["Institution"] = GrdQualification.Rows[i].Cells[2].Value;
                Datarow1["YearOfPasing"] = GrdQualification.Rows[i].Cells[3].Value;
                Datarow1["Per"] = GrdQualification.Rows[i].Cells[4].Value;
                Datarow1["SlNo"] = i + 1;
                DataEmpQual.Rows.Add(Datarow1);
                DataAllocate2 = DataEmpQual;
            }

            for (int i = 0; i < GrdProgramCert.Rows.Count - 1; i++)
            {
                Datarow5 = DataEmpProgram.NewRow();
                Datarow5["EmployeeCode"] = TxtEmployeeCode.Text;
                Datarow5["ProgramCode"] = GrdProgramCert.Rows[i].Cells[0].Value;
                Datarow5["ProgramName"] = GrdProgramCert.Rows[i].Cells[1].Value;
                Datarow5["SlNo"] = i + 1;
                DataEmpProgram.Rows.Add(Datarow5);
                DataAllocate5 = DataEmpProgram;
            }

            for (int i = 0; i < GrdExperience.Rows.Count - 1; i++)
            {
                Datarow2 = DataEmpExp.NewRow();
                Datarow2["EmployeeCode"] = TxtEmployeeCode.Text;
                Datarow2["Experience"] = GrdExperience.Rows[i].Cells[0].Value;
                Datarow2["Desgination"] = GrdExperience.Rows[i].Cells[1].Value;
                Datarow2["FromDate"] = GrdExperience.Rows[i].Cells[2].Value;
                Datarow2["ToDate"] = GrdExperience.Rows[i].Cells[3].Value;
                Datarow2["ExpYear"] = GrdExperience.Rows[i].Cells[4].Value;
                Datarow2["ExpMonth"] = GrdExperience.Rows[i].Cells[5].Value;
                Datarow2["SlNo"] = i + 1;
                DataEmpExp.Rows.Add(Datarow2);
                DataAllocate3 = DataEmpExp;
            }

           

            String Gender = "";
            int DailyTimeSheet = 0;
            int Present = 0;
            int SaturdayHoliday = 0;
            int SaturdayWorkingday = 0;
            int FirstInLastOut = 0;
            int OT = 0;
            int LunchApplicable = 0;
            int RotationalShift = 0;
            int outstationemployee = 0;
            if (ChkLunch.Checked == true)
            {
                LunchApplicable = 1;
            }
            else
            {
                LunchApplicable = 0;
            }
            if (ChkDailyTimeSheet.Checked == true)
            {
                DailyTimeSheet = 1;
            }
            else
            {
                DailyTimeSheet = 0;
            }
            if (ChkPresent.Checked == true)
            {
                Present = 1;
            }
            else
            {
                Present = 0;
            }
            if (ChkSatHoliday.Checked == true)
            {
                SaturdayHoliday = 1;
            }
            else
            {
                SaturdayHoliday = 0;
            }
            if (ChkSatWorking.Checked == true)
            {
                SaturdayWorkingday = 1;
            }
            else
            {
                SaturdayWorkingday = 0;
            }
            if (ChkFirstInLastOut.Checked == true)
            {
                FirstInLastOut = 1;
            }
            else
            {
                FirstInLastOut = 0;
            }
            if (chkoutstationemployee .Checked == true)
            {
                outstationemployee = 1;
            }
            else
            {
                outstationemployee = 0;
            }
            if (RdoBtnMale.Checked == true)
            {
                Gender = "Male";
            }
            else if (RdoBtnFemale.Checked == true)
            {
                Gender = "Female";
            }           
            String imgepath = "";
            string ImageName = "";
            if (PictureBox.ImageLocation != null && PictureBox.ImageLocation != "")
            {
                imgepath = PictureBox.ImageLocation.ToString();
                ImageName = TxtEmployeeCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";
            }
            else
            {
                ImageName = "";
            }
            ImagesToDataTable();

            string StrRevionFlag = "";
            if (ChkRevision.Checked == true)
            {
                StrRevionFlag = "1";
            }
            else
            {
                StrRevionFlag = "0";
            }
            string StrlateFlag = "";
            if (chklatecount.Checked == true)
            {
                StrlateFlag = "1";
            }
            else
            {
                StrlateFlag = "0";
            }
            if (ChkOt.Checked == true)
            {
                OT = 1;
            }
            else
            {
                OT = 0;
            }
            if (ChkRotational.Checked == true)
            {
                RotationalShift = 1;
            }
            else
            {
                RotationalShift = 0;
            }



            string StrRevFlag = "";
            if (ChkRevision.Checked == true)
            {
                StrRevFlag = "1";
            }
            else
            {
                StrRevFlag = "0";
            }
            int Weekly ;
            if (CheckWeekly.Checked == true)
            {
                Weekly = 1;
            }
            else
            {
                Weekly = 0;
            }
            //if (CmbCategory.Text == "Contract")
            //{
            //    // string StrInc = TxtEmployeeCode.Text.Substring(1, Convert.ToInt16(TxtVendorCode.Text.Length));
            //    string StrInc = TxtEmployeeCode.Text.Remove(0, Convert.ToInt16(TxtCtCode.Text.Length) + 1);
              
            //    StrTmpInc = StrInc;
            //}
            //else
            //{
                if (string.IsNullOrEmpty(StrTmpInc))
                {
                    StrTmpInc = "1";
                }
                TxtIncMat.Text = StrTmpInc;
            //}
            if (CmbWorkingStatus.Text == "Active")
            {
                TxtDateOfResign.Text = Convert.ToDateTime("1900-01-01 00:00:00.000").ToString("dd/MM/yyyy");
            }
            DtAllocate7 = DtData7;
           
               
                dt = BL.EmployeeMaster(CmbCategory.Text,CmbType.Text, TxtEmployeeCode.Text, TxtEmployeeName.Text, TxtIncMat.Text,TxtDepartmentCode.Text,TxtDesignationCode.Text,
                 Gender.ToString(), TxtDateOfBirth.Text, CmbMaritalStatus.Text, Convert.ToDateTime(TxtDateOfJoin.Text).ToString("dd/MM/yyyy"),
               TxtDateOfConfirm.Text, TxtInterviewDate.Text, TxtPFNo.Text,
                 txtESINo.Text, TxtCode.Text, TxtIDCardNo.Text, TxtSwapCardNo.Text, TxtBankName.Text, TxtSalaryACNo.Text, CmbIDProfType.Text, TxtIDProfNo.Text,
                 CmbWorkingStatus.Text, TxtWorkingHours.Text, TxtDateOfResign.Text, StrRevionFlag.ToString(), TxtRevisionNo.Text, TxtRevDate.Text,
                 SaturdayHoliday,SaturdayWorkingday,FirstInLastOut,
                 DailyTimeSheet,Present,StrlateFlag,CmbFatherHusband.Text,TxtSpouseName.Text, TxtTempAddress1.Text, TxtTempAddress2.Text, TxtTempCity.Text,
                 TxtTempPincode.Text, CmbTempState.Text, TxtTempCountry.Text, TxtTempPhoneNo.Text, TxtPermtAddress1.Text, TxtPermtAddress2.Text, TxtPermtCity.Text,
                 TxtPermtPincode.Text, CmbPermtState.Text, TxtPermtCounty.Text, TxtPermtPhoneNo.Text, FilePath.ToString(), TxtMobileNo1.Text, TxtEmail1.Text, TxtMobileNo2.Text, 
                 TxtEmail2.Text,  TxtPreviousExperiencedYears.Text, TxtPreviousExperiencedMonths.Text,TxtCurrentExperiencedYears.Text, TxtCurrentExperiencedMonths.Text, 
                 TxtExperiencedYears.Text, TxtExperiencedMonths.Text,SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                  DataAllocate1, DataAllocate2,DataAllocate3,  Type, OT, TxtOTRate.Text, StrRevFlag.ToString(), TxtRevNo.Text, TxtRevisionDate.Text,
                  DataAllocate4, TxtIFSCNo.Text, CmbBloodGrp.Text, TxtPanNo.Text, TxtShiftCode.Text, TxtStartTime.Text, TxtEndTime.Text, TxtWorkingHours.Text, TxtUANNO.Text,
                  TxtBankBranch.Text, TxtCtCode.Text, TxtWorkingCode.Text, LunchApplicable, TxtOTDivisible.Text,
                  CmbOTType.Text, RotationalShift, outstationemployee, cmbPFreq.Text, cmbESIreq.Text, DtAllocate7, TxtBussine.Text, TxtReportTo.Text, TxtEmpSkill.Text, DataAllocate5, FilePath1.ToString(),
                  Weekly);
                                                                                                                                            
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GrdRelations.Rows.Clear();
                GrdQualification.Rows.Clear();
                GrdExperience.Rows.Clear();
                GrdProgramCert.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("HR", "Employee");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectEmployeeMaster("", "", "EmpNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtEmployeeName, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "PFNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtPFNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "IDNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtIDCardNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "BankNameAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtBankName, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "ESINoAutoComplete");
                SW.SWSetAutoCompleteTextBox(txtESINo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "SwapCardNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtSwapCardNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "SalAccNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtSalaryACNo, DtSelect);
                DtSelect = BL.SelectEmployeeMaster("", "", "IDProfNoAutoComplete");
                SW.SWSetAutoCompleteTextBox(TxtIDProfNo, DtSelect);
                //*****//
                ChkRevision.Enabled = false;
                TxtRevisionNo.Enabled = false;
                TxtEmployeeCode.Enabled = true;
                TxtRevDate.Enabled = false;
                LblRevisionNo.Enabled = false;
                LblDateOfRevision.Enabled = false;
                CmbDepartment.Text = "";
                CmbCategory.Text = "";
                DTP4.Enabled = false;
                LblS13.Enabled = false;
                LblDateOfResign.Enabled = false;
                TxtDateOfResign.Enabled = false;
                DTP1.Enabled = false;
                LblS12.Visible = false;
                FillGrid();
               // LblVendor.Enabled = false;
                TxtCtCode.Enabled = false;
                TxtVendorCode.Enabled = false;
                TxtVendorName.Enabled = false;
                CmbOTType.SelectedIndex = -1;
               // LblS14.Visible = false;
               AutoEmployeeCode();
                PictureBox.ImageLocation = null;
                TxtEmployeeName.Focus();
                DtData7.Rows.Clear();
                CmbCategory.Enabled = true;
                CmbMaritalStatus.SelectedIndex = -1;
                CmbDepartment.SelectedIndex = -1;
                CmbIDProfType.SelectedIndex = -1;
                CmbFatherHusband.SelectedIndex = 0;
                BtnSubmit.Text = "&Submit";
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        public void ImagesToDataTable()
        {

            //String imgepath = "";
            //if (PictureBox.ImageLocation != null && PictureBox.ImageLocation != "")
            //{
            //    imgepath = PictureBox.ImageLocation.ToString();
            //}
            //if (PictureBox.ImageLocation != null && PictureBox.ImageLocation != "")
            //{
            //    if (StrAction != "DELETE")
            //    {
            //        Blayer BL = new Blayer();
            //        System.Data.DataSet DtAllocate = new System.Data.DataSet();
            //        System.IO.FileInfo VarFile = new System.IO.FileInfo(imgepath);
            //        string StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\";
            //        string StrFileName = TxtEmployeeCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";


            //        //// String WebProject="D:\\webproject\\images\\";
            //        String WebProject = "\\\\192.168.1.99\\swot\\WEBPROJECT\\VisitorHosting\\VisitorHosting\\Main\\images\\";
                   

            //        //    String WebProject = Path.GetDirectoryName(Application.ExecutablePath) + "\\NewPhots\\";

            //        string StrFileName1 = TxtEmployeeCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";


            //        if (!System.IO.Directory.Exists(WebProject))
            //        {
            //            System.IO.Directory.CreateDirectory(WebProject);
            //        }
            //        File.Copy(imgepath, WebProject + StrFileName1);
            //        FilePath1 = WebProject + StrFileName1;
            //        File.Copy(imgepath, StrFileName1);
            //        FilePath1 = StrFileName1;



            //        if (!System.IO.Directory.Exists(StrFolderPath))
            //        {
            //            System.IO.Directory.CreateDirectory(StrFolderPath);
            //        }
            //        File.Copy(imgepath, StrFolderPath + StrFileName);
            //        FilePath = StrFolderPath + StrFileName;
             
            //    }
            //}
            String imgepath = "";

            if (!string.IsNullOrEmpty(PictureBox.ImageLocation))
            {
                imgepath = PictureBox.ImageLocation.ToString();
            }

            if (!string.IsNullOrEmpty(imgepath))
            {
                if (StrAction != "DELETE")
                {
                    Blayer BL = new Blayer();
                    System.Data.DataSet DtAllocate = new System.Data.DataSet();

                    // Original file info
                    System.IO.FileInfo VarFile = new System.IO.FileInfo(imgepath);

                    // Local application folder (used previously) - NOT USED FOR PATH
                    string StrFolderPath = Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\";

                    // Unique filename
                    string StrFileName = TxtEmployeeCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";

                    //// ----------------------------  
                    //// 1️⃣ WEB PROJECT IMAGE COPY  
                    //// ----------------------------
                    //String WebProject = "\\\\192.168.1.99\\swot\\WEBPROJECT\\VisitorHosting\\VisitorHosting\\Main\\images\\";
                    //string StrFileName1 = TxtEmployeeCode.Text + DateTime.Now.ToString("ddMMyyyyhhmmss") + ".jpg";

                    //if (!Directory.Exists(WebProject))
                    //{
                    //    Directory.CreateDirectory(WebProject);
                    //}

                    //File.Copy(imgepath, WebProject + StrFileName1, true);
                    //FilePath1 = WebProject + StrFileName1;   // This is fine


                    // ------------------------------------  
                    // 2️⃣ FINAL FilePath → NETWORK LOCATION  
                    // ------------------------------------
                    //////string NetworkPhotoPath = @"\\192.168.1.58\e\Chirakkal\bin\Debug\Photos\";
                    ////string NetworkPhotoPath = @"\\192.168.0.58\D$\Swot\Chirakkal\bin\Debug\Photos\";
                    //string NetworkPhotoPath = @"\\192.168.0.58\d\Swot\Chirakkal\bin\Debug\Photos\";

                   //string NetworkPhotoPath = @"\\192.168.0.240,1433\d\Swot\Chirakkal\bin\Debug\Photos\";
                   string NetworkPhotoPath = @"D:\Swot\Chirakkal\bin\Debug\Photos\";
                 
                    // Create folder if not exists
                    if (!Directory.Exists(NetworkPhotoPath))
                    {
                        Directory.CreateDirectory(NetworkPhotoPath);
                    }

                    // Copy image to network shared folder
                    File.Copy(imgepath, NetworkPhotoPath + StrFileName, true);

                    // Store UNC path in FilePath (THIS IS WHAT YOU WANT)
                    FilePath = NetworkPhotoPath + StrFileName;
                }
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
              
              

                if (TxtEmployeeCode.Text == "")
                {
                    MessageBox.Show("Employee Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEmployeeCode.Focus();
                    return;
                }
               
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (cmbESIreq.Text == "Yes" && txtESINo.Text == "")
                        {
                            MessageBox.Show("ESINo is Must");
                            txtESINo.Focus();
                            return;
                        }
                        if (cmbPFreq.Text == "Yes" && TxtPFNo.Text == "")
                        {
                            MessageBox.Show("PFNo is must");
                            TxtPFNo.Focus();
                            return;
                        }
                        if (TxtWorkingName.Text == "")
                        {
                            MessageBox.Show("Working Location Should not be empty");
                            TxtShiftName.Focus();
                            return;
                        }

                        if (ChkRotational.Checked == false)
                        {
                            if (TxtShiftName.Text == "")
                            {
                                MessageBox.Show("Shift Name Should not be empty");
                                TxtShiftName.Focus();
                                return;
                            }
                        }

                        SalaryCalc();
                        for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
                        {
                            string EleName = Convert.ToString(GrdPayElementMap.Rows[i].Cells[0].Value);
                            if (EleName == "Salary")
                            {
                                double SalAmt = Convert.ToDouble(GrdPayElementMap.Rows[i].Cells[3].Value);
                                if (txtTotalAmount.Text == "") txtTotalAmount.Text = "0.0";
                                if (Math.Round(SalAmt, 0) != Math.Round(Convert.ToDouble(txtTotalAmount.Text), 0))
                                {
                                    MessageBox.Show("Salary Amount and Total Amount Mismatched", SW.strCompanyName);
                                    EmployeeTabControl.SelectedTab = CTC;
                                    return;
                                }
                                goto Con;
                            }
                        }

                    Con:
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            FillGrdPayelement();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Employee");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdRelations.Rows.Clear();
                    GrdQualification.Rows.Clear();
                    GrdProgramCert.Rows.Clear();
                    GrdExperience.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtEmployeeCode.Enabled = true;
                    ChkRevision.Enabled = false;
                    ChkRev.Enabled = false;
                    LblRevNo.Enabled = false;
                    TxtRevNo.Enabled = false;
                    TxtRevisionDate.Enabled = false;
                    GrdPayElementMap.Rows.Clear();
                    TxtRevisionNo.Enabled = false;
                    TxtRevDate.Enabled = false;
                    LblRevisionNo.Enabled = false;
                    LblDateOfRevision.Enabled = false;
                    DTP4.Enabled = false;
                    LblS13.Enabled = false;
                    LblDateOfResign.Enabled = false;
                    TxtDateOfResign.Enabled = false;
                    DTP1.Enabled = false;
                    LblS12.Visible = false;
                   // LblS14.Visible = false;
                    CmbDepartment.Text = "";
                    AutoEmployeeCode();
                    PictureBox.ImageLocation = null;
                    CmbCategory.Enabled = true;
                    TxtEmployeeName.Focus();
                    CmbMaritalStatus.SelectedIndex = -1;
                    CmbDepartment.SelectedIndex = -1;
                    CmbIDProfType.SelectedIndex = -1;
                    CmbFatherHusband.SelectedIndex = 0;
                    LblAttachment.Visible = false;
                    BtnSubmit.Text = "&Submit";
                    FillGrdPayelement();
                    TxtVendorCode.Enabled = false;
                    TxtCtCode.Enabled = false;
                    TxtVendorName.Enabled = false;
                    if (TxtOTDivisible.Text == "")
                    {
                        TxtOTDivisible.Text = "0";
                    }
                    CmbOTType.SelectedIndex = -1;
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

        private void TxtEmployeeCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmployeeCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_EmployeeMaster", "EmployeeCode", TxtEmployeeCode.Text) == false)
                        {
                            TxtEmployeeCode.Text = "";
                            TxtEmployeeCode.Focus();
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

        private void TxtDesignationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtDesignationName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    LblHp.Visible = true;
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

        private void TxtDesignationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DesignationMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDesignationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDesignationName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbDepartment_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbDepartment.Text != "")
                {
                    TxtDepartmentCode.Text = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", CmbDepartment.Text);
                }
                TxtDesignationName.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbDepartment_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrDepartmentName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbDepartment.Items.Clear();
                cmd = new SqlCommand("select distinct DepartmentName from Tbl_DepartmentMaster", con);
                TheReader = cmd.ExecuteReader();
                CmbDepartment.Items.Clear();
                while (TheReader.Read())
                {
                    StrDepartmentName = TheReader["DepartmentName"].ToString();

                    if (StrDepartmentName != "" && StrDepartmentName != null)
                    {
                        CmbDepartment.Items.Add(StrDepartmentName);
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

        private void CmbWorkingStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbWorkingStatus.Text == "Resign")
                {

                    LblDateOfResign.Enabled = true;
                    TxtDateOfResign.Enabled = true;
                    DTP1.Enabled = true;
                    LblS12.Visible = true;
                    DTP1.BringToFront();
                    TxtDateOfResign.Tag = "D Date Of Resign";
                }
                else
                {
                    
                    LblDateOfResign.Enabled = false;
                    TxtDateOfResign.Enabled = false;
                    DTP1.Enabled = false;
                    LblS12.Visible = false;
                    TxtDateOfResign.Tag = "";
                    TxtDateOfResign.Text = Convert.ToDateTime("1900-01-01 00:00:00.000").ToString("dd/MM/yyyy");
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

        private void CmbWorkingStatus_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Down || e.KeyCode == Keys.Up || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtDateOfJoin_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS9, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            
        }

        private void TxtDateOfJoin_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfJoin);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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

        private void TxtDateOfJoin_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfJoin.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfJoin.Text);
                        TxtDateOfJoin.Clear();
                        TxtDateOfJoin.Focus();
                    }
                    else
                    {
                        if (TxtDateOfConfirm.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Date Of Confirm", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfConfirm.Text), "Date Of Join") == false)
                            {
                                TxtDateOfJoin.Text = "";
                                TxtDateOfJoin.Focus();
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

        private void TxtDateOfJoin_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfJoin.Text.Length == 10)
                    {
                        DataTable ExpDtDate = new DataTable();
                        ExpDtDate = BL.EmployeeExperienceCal(TxtDateOfJoin.Text);
                        TxtCurrentExperiencedYears.Text = ExpDtDate.Rows[0][0].ToString();
                        TxtCurrentExperiencedMonths.Text = ExpDtDate.Rows[0][1].ToString();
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfJoin.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfJoin.Text != "")
                {
                    if (SW.ValidateLeafYear(TxtDateOfJoin) == false)
                    {
                        if (SW.EntryDtChk("Date Of Join", Convert.ToDateTime(TxtDateOfBirth.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Birth") == false)
                        {
                            TxtDateOfJoin.Clear();
                        }
                    }

                    else
                    {
                        MessageBox.Show("Invalid Date");
                        TxtDateOfJoin.Clear();
                    }
                }

                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfConfirm.Text != "")
                    {
                       // if (SW.EntryDtChkGrt("Date Of Join", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Confirm") == false)
                       // {
                            //TxtDateOfJoin.Text = "";
                            //TxtDateOfJoin.Focus();
                       // }
                    }
                }
                ValidDate();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfConfirm_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtDateOfConfirm, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfConfirm_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDateOfConfirm);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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

        private void TxtDateOfConfirm_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfConfirm.Text != "")
                {
                    if (TxtDateOfConfirm.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfConfirm.Text);
                        TxtDateOfConfirm.Clear();
                        TxtDateOfConfirm.Focus();
                    }
                    else
                    {
                        if (TxtDateOfJoin.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Confirm", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfConfirm.Text), "Date Of Jion") == false)
                            {
                                TxtDateOfConfirm.Text = "";
                                TxtDateOfConfirm.Focus();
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfConfirm.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfJoin.Text != "")
                {
                    if (TxtDateOfConfirm.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Confirm", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfConfirm.Text), "Date Of Join") == false)
                        {
                            TxtDateOfConfirm.Text = "";
                            TxtDateOfConfirm.Focus();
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

        private void TxtDateOfResign_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS12, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfResign_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfResign);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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

        private void TxtDateOfResign_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtDateOfResign.Text != "")
                {
                    if (TxtDateOfResign.Text.Length < 10)
                    {
                        SW.IsDate(TxtDateOfResign.Text);
                        TxtDateOfResign.Clear();
                        TxtDateOfResign.Focus();
                    }
                    else
                    {
                        if (TxtDateOfJoin.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Jion") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
                            }
                        }
                        //if (TxtDateOfConfirm.Text != "")
                        //{
                        //    if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Confirm") == false)
                        //    {
                        //        TxtDateOfResign.Text = "";
                        //        TxtDateOfResign.Focus();
                        //    }
                        //}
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfResign.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDateOfResign.Text != "")
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Jion") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    //if (TxtDateOfConfirm.Text != "")
                    //{
                    //    if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfResign.Text), "Date Of Confirm") == false)
                    //    {
                    //        TxtDateOfResign.Text = "";
                    //        TxtDateOfResign.Focus();
                    //    }
                    //}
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

        private void TxtInterviewDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblSIntviw, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInterviewDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtInterviewDate);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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

        private void TxtInterviewDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtInterviewDate.Text != "")
                {
                    if (TxtInterviewDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtInterviewDate.Text);
                        TxtInterviewDate.Clear();
                        TxtInterviewDate.Focus();
                    }
                    else
                    {
                        if (TxtDateOfJoin.Text != "")
                        {
                            if (SW.EntryDtChkGrt("Interview Date", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Date Of Joining") == false)
                            {
                                TxtInterviewDate.Text = "";
                                TxtInterviewDate.Focus();
                            }
                        }
                        if (TxtDateOfResign.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Interview Date") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
                            }
                        }
                        if (TxtDateOfResign.Text != "")
                        {
                            if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Join") == false)
                            {
                                TxtDateOfResign.Text = "";
                                TxtDateOfResign.Focus();
                            }
                        }
                    }

                    ValidDate();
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtDateOfResign.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtInterviewDate.Text != "")
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Revision", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Date Of Jion") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    if (TxtDateOfConfirm.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Revision", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Date Of Confirm") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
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

        private void ChkRevision_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
               
                if (StrAction == "Update")
                {
                    if (ChkRevision.Checked == true)
                    {
                        LblRevisionNo.Visible = true;
                        LblRevisionNo.Enabled = true;
                        LblDateOfRevision.Visible = true;
                        LblDateOfRevision.Enabled = true;
                        TxtRevisionNo.Visible = true;
                        TxtRevisionNo.Enabled = true;
                        TxtRevDate.Visible = true;
                        TxtRevDate.Enabled = true;
                        DTP4.Enabled = true;
                        DTP4.Visible = true;
                        DTP4.BringToFront();
                       /// LblS14.Visible = true;

                        int count = 0;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        SqlCommand cmd = new SqlCommand("Select Max(RevisionNo) as 'RevisionNo' From Tbl_EmployeeMasterRev Where EmployeeCode='" + TxtEmployeeCode.Text + "'", con);
                        SqlDataReader dr;
                        dr = cmd.ExecuteReader();

                        while (dr.Read())
                        {
                            if (dr["RevisionNo"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(dr["RevisionNo"].ToString());
                                count += 1;
                            }
                        }
                        TxtRevisionNo.Text = count.ToString();
                        dr.Close();
                        con.Close();
                        TxtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }

                    else
                    {
                        ChkRevision.Visible = true;
                        ChkRevision.Enabled = true;
                        groupBox4.Enabled = true;
                        DisplayHeaderTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value), "SelectRevision");
                        LblRevisionNo.Enabled = false;
                        LblDateOfRevision.Enabled = false;
                        TxtRevisionNo.Enabled = false;
                        TxtRevDate.Enabled = false;
                        DTP4.Enabled = false;
                       // LblS14.Visible = false;
                        //TxtRevisionNo.Clear();
                        //TxtRevDate.Clear();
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

        private void TxtDateOfBirth_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS6, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDateOfBirth_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {

                        SW.SWDate(keyascii, TxtDateOfBirth);
                        e.Handled = true;
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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

        private void TxtDateOfBirth_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {

                TxtDateOfBirth.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTempPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtTempPincode.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTempPincode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTempPincode.Text != "")
                {
                    if (TxtTempPincode.Text.Length < 6)
                    {
                        MessageBox.Show("Invalid PinCode", SW.strCompanyName);
                        TxtTempPincode.Focus();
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

        private void TxtTempPhoneNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890 ,-/\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else
                {
                    e.Handled = true;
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

        private void TxtPermtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPermtPincode.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPermtPincode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPermtPincode.Text != "")
                {
                    if (TxtPermtPincode.Text.Length < 6)
                    {
                        MessageBox.Show("Invalid PinCode", SW.strCompanyName);
                        TxtPermtPincode.Focus();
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

        private void TxtPermtPhoneNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890 ,-/\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else
                {
                    e.Handled = true;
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

        private void TxtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else
                {
                    e.Handled = true;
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

        private void TxtMobilNo2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else
                {
                    e.Handled = true;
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

        private void TxtEmail_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
             @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
             @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtEmail1.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtEmail1.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invaid E-Mail",SW.strCompanyName);
                        TxtEmail1.Clear();
                        TxtEmail1.Focus();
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

        private void TxtEmail2_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
             @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
             @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtEmail2.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtEmail2.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invaid E-Mail", SW.strCompanyName);
                        TxtEmail2.Clear();
                        TxtEmail2.Focus();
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
             
        private void TxtPreviousExperiencedYears_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPreviousExperiencedYears.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.NumbersOnly(TxtPreviousExperiencedMonths.Text, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedMonths_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtPreviousExperiencedMonths.Text != "")
                {
                    if (Convert.ToDouble(TxtPreviousExperiencedMonths.Text) > 11)
                    {
                        MessageBox.Show("No of Previous Experienced Months shoud not be greater then 11", SW.strCompanyName);
                        TxtPreviousExperiencedMonths.Text = "";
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

        private void TxtCurrentExperiencedYears_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtCurrentExperiencedYears_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedMonths_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtCurrentExperiencedMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtExperiencedYears_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtExperiencedYears_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtExperiencedMonths_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtExperiencedMonths_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSelectImage_Click(object sender, EventArgs e)
        {
            try
            {
                OpenFileDialog.Title = "Select a File";
                //OpenFileDialog.Filter = "Image File|*.jpg||*.gif||*.bmp||*.jpeg";
                OpenFileDialog.Filter = "Image Files (*.jpg;*.jpeg;*.bmp;*.gif)|*.jpg;*.jpeg;*.bmp;*.gif";
                OpenFileDialog.FileName = "";
                if (OpenFileDialog.ShowDialog() != DialogResult.Cancel)
                {
                    string photo;
                    photo = OpenFileDialog.FileName; ;
                    if (photo != "")
                    {
                        PictureBox.ImageLocation = photo.ToString();
                        PictureBox.SizeMode = PictureBoxSizeMode.StretchImage;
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

        private void BtnClearImage_Click(object sender, EventArgs e)
        {
            try
            {
                PictureBox.ImageLocation = null;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            IncNo = SW.SWGetMaxCode("Tbl_EmployeeMaster", "IncNo", "", "", MdlAuto.StrAccYear, "");
            TxtIncMat.Text = Convert.ToString(String.Format("{0:D3}", IncNo));
            if (TxtOTDivisible.Text == "")
            {
                TxtOTDivisible.Text = "0";
            }
        }

        private void AutoEmployeeCode()
        {
            if (CmbType.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (CmbType.Text.ToUpper() == "CONTRACT")
                    {
                        if (!string.IsNullOrEmpty(TxtCtCode.Text))
                        {
                            if (StrAction == "Save")
                            {
                                if (TxtCtCode.Text != "")
                                {
                                    String str1, TmpStr;
                                    SqlConnection con;
                                    con = SW.SwotConnection();
                                    con.Open();
                                    str1 = "Select MAX(incNo) EmployeeCode From Tbl_EmployeeMaster where EmployeeType='CONTRACT' and contractCode='" + TxtCtCode.Text + "' ";
                                    SqlCommand cmd = new SqlCommand(str1, con);
                                    SqlDataReader dr = cmd.ExecuteReader();
                                    while (dr.Read())
                                    {
                                        TmpStr = dr["EmployeeCode"].ToString();
                                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D4}", 1));

                                            String EmpCode = "C" + TxtCtCode.Text + Convert.ToString(string.Format("{0:D4}", 1));
                                            TxtEmployeeCode.Text = EmpCode.ToString();

                                        }
                                        else
                                        {
                                            StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                                            String EmpCode = "C" + TxtCtCode.Text + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
                                            TxtEmployeeCode.Text = EmpCode.ToString();
                                        }
                                    }
                                    dr.Close();
                                    con.Close();
                                }
                            }
                        }
                    }
                    else
                    {
                        String str1, TmpStr;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        str1 = "Select MAX(IncNo) as EmployeeCode From Tbl_EmployeeMaster where EmployeeType!='CONTRACT'";
                        SqlCommand cmd = new SqlCommand(str1, con);
                        SqlDataReader dr = cmd.ExecuteReader();
                        while (dr.Read())
                        {
                            TmpStr = dr["EmployeeCode"].ToString();
                            if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                            {
                                StrTmpInc = "0001";
                                String EmpCode = "M0001";
                                TxtEmployeeCode.Text = EmpCode.ToString();
                            }
                            else
                            {
                                StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
                                String EmpCode = "M" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
                                TxtEmployeeCode.Text = EmpCode.ToString();
                            }
                        }
                        dr.Close();
                        con.Close();
                    }
                }
            }


            
            if (TxtOTDivisible.Text == "")
            {
                TxtOTDivisible.Text = "0";
            }
        }

        //private void AutoEmployeeCode()
        //{
        //    if (CmbCategory.Text == "Employee")
        //    {
        //        if (StrAction == "Save")
        //        {
        //            if (CmbType.Text == "CONTRACT")
        //            {
        //                if (!string.IsNullOrEmpty(TxtCtCode.Text))
        //                {
        //                    if (StrAction == "Save")
        //                    {
        //                        String str1, TmpStr;
        //                        SqlConnection con;
        //                        con = SW.SwotConnection();
        //                        con.Open();
        //                        str1 = "Select MAX(incNo) EmployeeCode From Tbl_EmployeeMaster where EmployeeType='Contract' and contractCode='" + TxtCtCode.Text + "' ";
        //                        SqlCommand cmd = new SqlCommand(str1, con);
        //                        SqlDataReader dr = cmd.ExecuteReader();
        //                        while (dr.Read())
        //                        {
        //                            TmpStr = dr["EmployeeCode"].ToString();
        //                            if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
        //                            {
        //                                StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
        //                                //String EmpCode = "3" + TxtCtCode.Text + "0001";

        //                                String EmpCode = "3" + TxtCtCode.Text + Convert.ToString(string.Format("{0:D4}",1));
        //                                TxtEmployeeCode.Text = EmpCode.ToString();

        //                                //TxtEmployeeCode.Text = StrTmpInc.ToString();
        //                            }
        //                            else
        //                            {
        //                                StrTmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
        //                                String EmpCode = "3" + TxtCtCode.Text + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
        //                                TxtEmployeeCode.Text = EmpCode.ToString();
        //                            }
        //                        }
        //                        dr.Close();
        //                        con.Close();
        //                    }
        //                }
        //            }
        //            else
        //            {
        //                String str1, TmpStr;
        //                SqlConnection con;
        //                con = SW.SwotConnection();
        //                con.Open();
        //                str1 = "Select MAX(IncNo) as EmployeeCode From Tbl_EmployeeMaster where EmployeeCategory='Employee'";
        //                SqlCommand cmd = new SqlCommand(str1, con);
        //                SqlDataReader dr = cmd.ExecuteReader();
        //                while (dr.Read())
        //                {
        //                    TmpStr = dr["EmployeeCode"].ToString();
        //                    if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
        //                    {
        //                        StrTmpInc = "0001";
        //                        String EmpCode = "10001";
        //                        TxtEmployeeCode.Text = EmpCode.ToString();
        //                    }
        //                    else
        //                    {
        //                        StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
        //                        String EmpCode = "1" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
        //                        TxtEmployeeCode.Text = EmpCode.ToString();
        //                    }
        //                }
        //                dr.Close();
        //                con.Close();
        //            }
        //        }
        //    }
        //    else if (CmbCategory.Text == "Contract")
        //    {
        //        if (StrAction == "Save")
        //        {

        //            String str1, TmpStr;
        //            SqlConnection con;
        //            con = SW.SwotConnection();
        //            con.Open();
        //            str1 = "Select MAX(IncNo) as EmployeeCode From Tbl_EmployeeMaster where EmployeeCategory='Contract'";
        //            SqlCommand cmd = new SqlCommand(str1, con);
        //            SqlDataReader dr = cmd.ExecuteReader();
        //            while (dr.Read())
        //            {
        //                TmpStr = dr["EmployeeCode"].ToString();
        //                if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
        //                {
        //                    StrTmpInc = "0001";
        //                    String EmpCode = "20001";
        //                    TxtEmployeeCode.Text = EmpCode.ToString();
        //                }
        //                else
        //                {
        //                    StrTmpInc = Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
        //                    String EmpCode = "2" + "" + Convert.ToString(string.Format("{0:D4}", Convert.ToInt64(TmpStr) + 1));
        //                    TxtEmployeeCode.Text = EmpCode.ToString();
        //                }
        //            }
        //            dr.Close();
        //            con.Close();

        //        }
        //    }


        //}

        private void TxtSEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmployeeMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSEmployeeCode, LblSHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //MdlAuto.StrSearchText = e.KeyChar.ToString();
                    Callsearch("EmployeeMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    //MdlAuto.StrSearchText = "";
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEmployeeCode.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    //if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text != "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where EmployeeCode='" + TxtSEmployeeCode.Text + "' and DesignationCode='" + TxtSDesignationCode.Text + "' and DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                    //}
                    //else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text == "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where EmployeeCode='" + TxtSEmployeeCode.Text + "' and DesignationCode='" + TxtSDesignationCode.Text + "'";
                    //}
                    //else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text != "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where EmployeeCode='" + TxtSEmployeeCode.Text + "' and DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                    //}
                    if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                      "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = '" + TxtSEmployeeCode.Text + "')";
                        }
                        else
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                        else
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                      ////      StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                      //      StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                        else
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)"; 
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                         ////   StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                         //   StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                    "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                    "WHERE a.DesignationCode = b.DesignationCode " +
                                    "AND a.DepartmentCode = c.DepartmentCode " +
                                    "AND b.DepartmentCode = c.DepartmentCode " +
                                    "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                    "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                    "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                    "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)"; 
                        }
                        else
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                        else
                        {
                          ////  StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                          //  StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                           // StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                        else
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.WorkingStatus = 'Active' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                        else
                        {
                         ////   StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                         //   StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                    "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                    "WHERE a.DesignationCode = b.DesignationCode " +
                                    "AND a.DepartmentCode = c.DepartmentCode " +
                                    "AND b.DepartmentCode = c.DepartmentCode " +
                                    "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                    "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                    "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                    "AND a.WorkingStatus = 'Active' " +
                                    "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";        
                        }
                    }
                    else
                    {
                        if (ChkResign.Checked == true)
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                    "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                    "WHERE a.DesignationCode = b.DesignationCode " +
                                    "AND a.DepartmentCode = c.DepartmentCode " +
                                    "AND b.DepartmentCode = c.DepartmentCode " +
                                    "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                    "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                        else
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Active'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.SwapCardNo='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.SwapCardNo = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                        }
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    //if (TheReader.HasRows)
                    //{

                        //DataTable dt2 = new DataTable();
                        //dt2.Load(TheReader);
                        //GrdEmployee.AutoGenerateColumns = false;
                        //GrdEmployee.DataSource = dt2;
                        //SW.SWRowHeaderNo(GrdEmployee);

                        GrdEmployee.Rows.Clear();
                        while (TheReader.Read())
                        {
                            GrdEmployee.Rows.Add();
                            GrdEmployee.Rows[row].Cells[0].Value = TheReader["SwapCardNo"].ToString();
                            GrdEmployee.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
                            GrdEmployee.Rows[row].Cells[2].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TheReader["DesignationCode"].ToString());
                            GrdEmployee.Rows[row].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                            GrdEmployee.Rows[row].Cells[4].Value = TheReader["RevisionNo"].ToString();
                            //GrdEmployee.Rows[row].Cells[5].Value = TheReader["EmployeeType"].ToString();
                            row += 1;
                        }

                    //}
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

        private void TxtSEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtSEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DesignationMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDesignationCode, LblSHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DesignationMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DesignationMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesignationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDesignationCode.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    //if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and EmployeeCode='" + TxtSEmployeeCode.Text + "' and DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                    //}
                    //else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                    //}
                    //else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where DesignationCode='" + TxtSDesignationCode.Text + "' and DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                    //}

                    if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        DataTable dt3 = new DataTable();
                        dt3.Load(TheReader);

                        GrdEmployee.AutoGenerateColumns = false;
                        GrdEmployee.DataSource = dt3;
                        SW.SWRowHeaderNo(GrdEmployee);

                        //GrdEmployee.Rows.Clear();
                        //while (TheReader.Read())
                        //{
                        //    GrdEmployee.Rows.Add();
                        //    GrdEmployee.Rows[row].Cells[0].Value = TheReader["EmployeeCode"].ToString();
                        //    GrdEmployee.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
                        //    GrdEmployee.Rows[row].Cells[2].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TheReader["DesignationCode"].ToString());
                        //    GrdEmployee.Rows[row].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                        //    GrdEmployee.Rows[row].Cells[4].Value = TheReader["RevisionNo"].ToString();
                        //    //GrdEmployee.Rows[row].Cells[5].Value = TheReader["EmployeeType"].ToString();
                        //    row += 1;
                        //}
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

        private void TxtSDesignationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtSDesignationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DepartmentMaster");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDepartmentCode, LblSHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DepartmentMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DepartmentMaster");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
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

        private void TxtSDepartmentName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDepartmentCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSDepartmentCode.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    //if (TxtSDepartmentCode.Text != "" && TxtSDesignationCode.Text != "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "' and EmployeeCode='" + TxtSEmployeeCode.Text + "' and DesignationCode='" + TxtSDesignationCode.Text + "'";
                    //}
                    //else if (TxtSDepartmentCode.Text != "" && TxtSDesignationCode.Text == "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "' and EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                    //}
                    //else if (TxtSDepartmentCode.Text == "" && TxtSDesignationCode.Text != "")
                    //{
                    //    StrSql = "Select Distinct EmployeeCode,EmployeeName,DesignationCode,DepartmentCode,RevisionNo From Tbl_EmployeeMasterRev Where DepartmentCode='" + TxtSDepartmentCode.Text + "' and DesignationCode='" + TxtSDesignationCode.Text + "'";
                    //}
                    if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text == "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text == "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    else
                    {
                        if (ChkResign.Checked == true)
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Resign'";
                        }
                        else
                        {
                            StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                        }
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        DataTable dt4 = new DataTable();
                        dt4.Load(TheReader);
                        GrdEmployee.AutoGenerateColumns = false;
                        GrdEmployee.DataSource = dt4;
                        SW.SWRowHeaderNo(GrdEmployee);

                        //GrdEmployee.Rows.Clear();
                        //while (TheReader.Read())
                        //{
                        //    GrdEmployee.Rows.Add();
                        //    GrdEmployee.Rows[row].Cells[0].Value = TheReader["EmployeeCode"].ToString();
                        //    GrdEmployee.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
                        //    GrdEmployee.Rows[row].Cells[2].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TheReader["DesignationCode"].ToString());
                        //    GrdEmployee.Rows[row].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                        //    GrdEmployee.Rows[row].Cells[4].Value = TheReader["RevisionNo"].ToString();
                        //    //GrdEmployee.Rows[row].Cells[5].Value = TheReader["EmployeeType"].ToString();
                        //    row += 1;
                        //}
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

        private void TbCtrlEmployee_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlEmployee.SelectedTab.Text == "Edit")
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWCntrlsClear(this);
                    GrdProgramCert.Rows.Clear();
                    GrdRelations.Rows.Clear();
                    GrdQualification.Rows.Clear();
                    GrdExperience.Rows.Clear();
                    DtData7.Rows.Clear();
                    FillGrid();
                    TxtSEmployeeCode.Focus();
                    TxtInterviewDate.Visible = true;
                    FillGrdPayelement();
                    PictureBox.ImageLocation = null;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData7.Rows.Clear();
                        StrAction = "Save";
                        ChkRevision.Enabled = false;
                        TxtRevisionNo.Enabled = false;
                        TxtInterviewDate.Enabled = false;
                        LblRevisionNo.Enabled = false;
                        LblDateOfRevision.Enabled = false;
                        DTP4.Enabled = false;
                        LblS13.Enabled = false;
                        LblDateOfResign.Enabled = false;
                        TxtDateOfResign.Enabled = false;
                        DTP1.Enabled = false;
                        LblS12.Visible = false;
                        // LblS14.Visible = false;
                        AutoEmployeeCode();
                        CmbCategory.Enabled = true;
                        TxtInterviewDate.Visible = true;
                        TxtEmployeeName.Focus();
                        FillGrdPayelement();
                        TxtVendorCode.Enabled = false;
                        TxtCtCode.Enabled = false;
                        TxtVendorName.Enabled = false;
                        PictureBox.ImageLocation = null;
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
                //TheReader.Close();
                //con.Close();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                CmbSCategory.SelectedIndex = -1;
                CmbFatherHusband.SelectedIndex = 0;
                FillGrid();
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
                //TheReader.Close();
                //con.Close();
                //TxtSEmployeeCode.Focus();
            }
        }

        public void DisplayExcel(String EmployeeCode, String Type)
        {

            DataTable dt = new DataTable();
            String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);

            dt = BL.SelectEmployeeMaster(EmployeeCode1,"", "SelectExcel");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                DtData7 = dt.Copy();
            }
            


        }

        private void GrdEmployee_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdEmployee.CurrentCell.ColumnIndex == 6)
                    {
                        FrmEmployee_Activated("", e);
                        SW.SetFunctionalrights("HR", "Employee");
                        String StrDepartmentName = "";
                        con = SW.SwotConnection();
                        con.Open();
                        CmbDepartment.Items.Clear();
                        CmbType.Text=(Convert.ToString(GrdEmployee.CurrentRow.Cells[5].Value));
                        cmd = new SqlCommand("select distinct DepartmentName from Tbl_DepartmentMaster", con);
                        TheReader = cmd.ExecuteReader();
                        CmbDepartment.Items.Clear();
                        while (TheReader.Read())
                        {
                            StrDepartmentName = TheReader["DepartmentName"].ToString();

                            if (StrDepartmentName != "" && StrDepartmentName != null)
                            {
                                CmbDepartment.Items.Add(StrDepartmentName);
                            }
                        }
                        StrAction = "Update";
                        DisplayHeaderTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value), "SelectRevision");
                        DisplayRelationTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "SelectRlation");
                        DisplayQualificTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "SelectQualific");
                        DisplayProgram(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "SelectProgram");
                        FillGrdPayelement();
                        DisplayPayelement(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "SelectPayelement");
                       // DisplayDtTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value), "SelectDt");
                        DisplayPayElementTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value), "SelectHt");
                        DisplayExpTable(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "SelectExp");
                        DisplayExcel(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "SelectExcel");
                        TbCtrlEmployee.SelectedTab = Add;
                        TxtEmployeeCode.Enabled = false;
                        TxtEmployeeName.Focus();

                        groupBox4.Enabled = true;
                        ChkRevision.Visible = true;
                        ChkRevision.Enabled = true;
                       
                        BtnSubmit.Text = "&Update";
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdEmployee.CurrentCell.ColumnIndex == 7)
                    {
                        FrmEmployee_Activated("", e);
                        SW.SetFunctionalrights("HR", "Employee");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Employee Code", "Tbl_Attendance", "EmployeeCode", Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "", "", "Attendance"))
                        {
                            if (SW.ChkReverseData("This Employee Code", "Tbl_AttandanceEntry", "EmployeeCode", Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "", "", "Attendance Entry"))
                            {
                                if (SW.ChkReverseData("This Employee Code", "Tbl_SalaryProcess", "EmployeeCode", Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), "", "", "Salary Process"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        String ImageUrl = SW.SWGet_Name("ImagePath", "Tbl_EmployeeMaster", "EmployeeCode", Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value));
                                        if (ImageUrl != "")
                                        {
                                            File.Delete(Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\" + ImageUrl);
                                        }
                                        DeleteDtData = BL.SelectEmployeeMaster(Convert.ToString(GrdEmployee.CurrentRow.Cells[0].Value), Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value), "Delete");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                            //***Auto Complete
                                            DataTable DtSelect = new DataTable();
                                            DtSelect = BL.SelectEmployeeMaster("", "", "EmpNameAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtEmployeeName, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "PFNoAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtPFNo, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "IDNoAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtIDCardNo, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "BankNameAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtBankName, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "ESINoAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(txtESINo, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "SwapCardNoAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtSwapCardNo, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "SalAccNoAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtSalaryACNo, DtSelect);
                                            DtSelect = BL.SelectEmployeeMaster("", "", "IDProfNoAutoComplete");
                                            SW.SWSetAutoCompleteTextBox(TxtIDProfNo, DtSelect);
                                            //*****//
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
                //TheReader.Close();
                //con.Close();
            }
        }

        private void GrdEmployee_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmployee);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEmployee_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmployee);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EmployeeCode, String RevisionNo, String Type)
        {
            isFormLoading = true;   // 🔴 VERY IMPORTANT
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(EmployeeCode, RevisionNo, Type);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
                {
                    TxtIncMat.Text = SelectDtData.Rows[i]["IncNo"].ToString();
                    CmbCategory.Text = SelectDtData.Rows[i]["EmployeeCategory"].ToString();
                    CmbType.Text = SelectDtData.Rows[i]["EmployeeType"].ToString();
                    TxtEmployeeCode.Text = SelectDtData.Rows[i]["EmployeeCode"].ToString();
                    TxtEmployeeName.Text = SelectDtData.Rows[i]["EmployeeName"].ToString();
                    TxtDepartmentCode.Text = SelectDtData.Rows[i]["DepartmentCode"].ToString();
                    CmbDepartment.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", SelectDtData.Rows[i]["DepartmentCode"].ToString());
                    TxtDesignationCode.Text = SelectDtData.Rows[i]["DesignationCode"].ToString();
                    TxtDesignationName.Text = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", SelectDtData.Rows[i]["DesignationCode"].ToString());
                    
                    if (SelectDtData.Rows[i]["Gender"].ToString() == "Male")
                    {
                        RdoBtnMale.Checked = true;
                    }
                    else if (SelectDtData.Rows[i]["Gender"].ToString() == "Female")
                    {
                        RdoBtnFemale.Checked = true;
                    }
                    if (SelectDtData.Rows[i]["DateOfBirth"].ToString() == "01/01/1900" || SelectDtData.Rows[i]["DateOfBirth"] == DBNull.Value || SelectDtData.Rows[i]["DateOfBirth"].ToString()=="")
                    {
                        TxtDateOfBirth.Text = "";
                    }
                    else
                    {
                        TxtDateOfBirth.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfBirth"].ToString()).ToString("dd/MM/yyyy");
                    }            
                    CmbMaritalStatus.Text = SelectDtData.Rows[i]["MaritalSatus"].ToString();
                    if (SelectDtData.Rows[i]["DateOfJoin"].ToString() == "01/01/1900" || SelectDtData.Rows[i]["DateOfJoin"] == DBNull.Value)
                    {
                        TxtDateOfJoin.Text = "";
                    }
                    else
                    {
                        TxtDateOfJoin.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfJoin"].ToString()).ToString("dd/MM/yyyy");
                    }
                    if (SelectDtData.Rows[i]["DateOfConfirm"].ToString() == "01/01/1900" || SelectDtData.Rows[i]["DateOfConfirm"] == DBNull.Value)
                    {
                        TxtDateOfConfirm.Text = "";
                    }
                    else
                    {
                        TxtDateOfConfirm.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfConfirm"].ToString()).ToString("dd/MM/yyyy");
                    }

                    TxtInterviewDate.Visible = true;
                    if (SelectDtData.Rows[i]["InterviewDate"].ToString() == "01/01/1900" || SelectDtData.Rows[i]["InterviewDate"] == DBNull.Value)
                    {
                        TxtInterviewDate.Text = "";
                    }
                    else
                    {
                        TxtInterviewDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["InterviewDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    
                    TxtPFNo.Text = SelectDtData.Rows[i]["PFNo"].ToString();
                    txtESINo.Text = SelectDtData.Rows[i]["ESINo"].ToString();
                    TxtCode.Text = SelectDtData.Rows[i]["LocationCode"].ToString();
                    txtCostCenter.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtCode.Text, "", "", "", "");
                    TxtIDCardNo.Text = SelectDtData.Rows[i]["IDCardNo"].ToString();
                    TxtSwapCardNo.Text = SelectDtData.Rows[i]["SwapCardNo"].ToString();
                    TxtBankName.Text = SelectDtData.Rows[i]["BankName"].ToString();
                    TxtSalaryACNo.Text = SelectDtData.Rows[i]["SalaryACNo"].ToString();
                    CmbIDProfType.Text = SelectDtData.Rows[i]["IDProfType"].ToString();
                    TxtIDProfNo.Text = SelectDtData.Rows[i]["IDProfNo"].ToString();
                    CmbWorkingStatus.Text = SelectDtData.Rows[i]["WorkingStatus"].ToString();
                    TxtEmpSkill.Text = SelectDtData.Rows[i]["EmpSkill"].ToString();
                    TxtWorkingHours.Text = SelectDtData.Rows[i]["NormalWorkingHours"].ToString();
                    if (Convert.ToDateTime(SelectDtData.Rows[i]["DateOfResign"]).ToString("dd/MM/yyyy") == "01/01/1900" ||  SelectDtData.Rows[i]["DateOfResign"].ToString() == "")
                    {
                        TxtDateOfResign.Text = "";
                    }
                    else
                    {
                        TxtDateOfResign.Text = Convert.ToDateTime(SelectDtData.Rows[i]["DateOfResign"].ToString()).ToString("dd/MM/yyyy");
                    }
                    int SaturdayHoliday;
                    string SatHoliday = SelectDtData.Rows[i]["SaturdayHoliday"].ToString();
                    if (SatHoliday != "" && SatHoliday != null)
                    {
                        SaturdayHoliday = Convert.ToInt32(SatHoliday);
                        if (SaturdayHoliday == 1)
                        {
                            ChkSatHoliday.Checked = true;
                        }
                    }
                    int SaturdayWorkingday;
                    string SatWorking = SelectDtData.Rows[i]["SaturdayWorkingday"].ToString();
                    if (SatWorking != "" && SatWorking != null)
                    {
                        SaturdayWorkingday = Convert.ToInt32(SatWorking);
                        if (SaturdayWorkingday == 1)
                        {
                            ChkSatWorking.Checked = true;
                        }
                    }
                    //int WeeklyCheck;
                    //string Weekly = SelectDtData.Rows[i]["Weekly"].ToString();
                    //if (Weekly != "" && Weekly != null)
                    //{
                    //    WeeklyCheck = Convert.ToInt32(Weekly);
                    //    if (WeeklyCheck == 1)
                    //    {
                    //        CheckWeekly.Checked = true;
                    //    }
                    //}
                    int weeklyFromDB = 0;

                    if (SelectDtData.Rows[i]["Weekly"] != DBNull.Value)
                    {
                        weeklyFromDB = Convert.ToInt32(SelectDtData.Rows[i]["Weekly"]);
                    }

                    oldWeeklyValue = (weeklyFromDB == 1);
                    CheckWeekly.Checked = oldWeeklyValue;




                    int FirstInLastOut;
                    string FILO = SelectDtData.Rows[i]["FirstInLastOut"].ToString();
                    if (FILO != "" && FILO != null)
                    {
                        FirstInLastOut = Convert.ToInt32(FILO);
                        if (FirstInLastOut == 1)
                        {
                            ChkFirstInLastOut.Checked = true;
                        }
                    }
                    int DailyTimeSheet;
                    string Daily = SelectDtData.Rows[i]["DailyTimeSheet"].ToString();
                    if (Daily != "" && Daily != null)
                    {
                        DailyTimeSheet = Convert.ToInt32(Daily);
                        if (DailyTimeSheet == 1)
                        {
                            ChkDailyTimeSheet.Checked = true;
                        }
                    }
                    int Present;
                    string Presentstr = SelectDtData.Rows[i]["Present"].ToString();
                    if (Convert.ToString(Presentstr) == "")
                    {
                        Present = 0;
                    }
                    else
                    {
                        Present = Convert.ToInt32(Presentstr);
                    }
                    if (Present == 1)
                    {
                        ChkPresent.Checked = true;
                    }
                    string LATECOUNT = SelectDtData.Rows[i]["latecount"].ToString();
                    if (LATECOUNT == "1")
                    {
                        chklatecount.Checked = true;
                    }
                    string LunchAppl = SelectDtData.Rows[i]["LunchApplicable"].ToString();
                    if (LunchAppl == "1")
                    {
                        ChkLunch.Checked = true;
                    }
                    string Outstationemp = SelectDtData.Rows[i]["OutStationEmployee"].ToString();
                    if (Outstationemp == "1")
                    {
                        chkoutstationemployee .Checked = true;
                    }
                    CmbFatherHusband.Text = SelectDtData.Rows[i]["FatherOrHusband"].ToString();
                    TxtSpouseName.Text = SelectDtData.Rows[i]["SpouseName"].ToString();
                    TxtTempAddress1.Text = SelectDtData.Rows[i]["TempAddress1"].ToString();
                    TxtTempAddress2.Text = SelectDtData.Rows[i]["TempAddress2"].ToString();
                    TxtTempCity.Text = SelectDtData.Rows[i]["TempCity"].ToString();
                    TxtTempPincode.Text = SelectDtData.Rows[i]["TempPincode"].ToString();
                    CmbTempState.Text = SelectDtData.Rows[i]["TempState"].ToString();
                    TxtTempCountry.Text = SelectDtData.Rows[i]["TempCountry"].ToString();
                    TxtTempPhoneNo.Text = SelectDtData.Rows[i]["TempPhoneNo"].ToString();
                    TxtPermtAddress1.Text = SelectDtData.Rows[i]["PermtAddress1"].ToString();
                    TxtPermtAddress2.Text = SelectDtData.Rows[i]["PermtAddress2"].ToString();
                    TxtPermtCity.Text = SelectDtData.Rows[i]["PermtCity"].ToString();
                    TxtPermtPincode.Text = SelectDtData.Rows[i]["PermtPincode"].ToString();
                    CmbPermtState.Text = SelectDtData.Rows[i]["PermtState"].ToString();
                    TxtPermtCounty.Text = SelectDtData.Rows[i]["PermtCountry"].ToString();
                    TxtPermtPhoneNo.Text = SelectDtData.Rows[i]["PermtPhoneNo"].ToString();              
                    if (Convert.ToString(SelectDtData.Rows[i]["ImagePath"]) != "")
                    {
                        PictureBox.ImageLocation = SelectDtData.Rows[i]["ImagePath"].ToString();
                            //Path.GetDirectoryName(Application.ExecutablePath) + "\\Photos\\" + SelectDtData.Rows[i]["ImagePath"].ToString();
                        PictureBox.SizeMode = PictureBoxSizeMode.StretchImage;                       
                    }               
                    TxtMobileNo1.Text = SelectDtData.Rows[i]["MobileNo1"].ToString();
                    TxtEmail1.Text = SelectDtData.Rows[i]["Email1"].ToString();
                    TxtMobileNo2.Text = SelectDtData.Rows[i]["MobileNo2"].ToString();
                    TxtEmail2.Text = SelectDtData.Rows[i]["Email2"].ToString();
                    TxtPreviousExperiencedYears.Text = SelectDtData.Rows[i]["PreviousExperiencedYear"].ToString();
                    TxtPreviousExperiencedMonths.Text = SelectDtData.Rows[i]["PreviousExperiencedMonth"].ToString();
                    TxtCurrentExperiencedYears.Text = SelectDtData.Rows[i]["CurrentExperiencedYear"].ToString();
                    TxtCurrentExperiencedMonths.Text = SelectDtData.Rows[i]["CurrentExperiencedMonth"].ToString();
                    TxtExperiencedYears.Text = SelectDtData.Rows[i]["ExperiencedYear"].ToString();
                    TxtExperiencedMonths.Text = SelectDtData.Rows[i]["ExperiencedMonth"].ToString();                                                                                                                                                                                                                                                                                                                                                                                                                           
                    TxtRevisionNo.Text = SelectDtData.Rows[i]["RevisionNo"].ToString();
                    string revno = Convert.ToDateTime(SelectDtData.Rows[i]["RevisionDate"]).ToString("dd/MM/yyyy");
                    if (revno == "01/01/1900")//  || SelectDtData.Rows[i]["RevisionDate"] == "")
                    {
                        TxtRevDate.Text = "";
                    }
                    else
                    {
                        TxtRevDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RevisionDate"]).ToString("dd/MM/yyyy");
                    }
                    if (TxtRevisionNo.Text == "0")
                    {
                        TxtRevDate.Text = "";
                    }                                   
                    StrTmpInc = SelectDtData.Rows[i]["IncNo"].ToString();                    
                    ChkRevision.Visible = true;
                    CmbCategory.Enabled = true;
                   string  ChkOtrate = SelectDtData.Rows[i]["OT"].ToString();
                   //int ChkOtr = Convert.ToInt32(ChkOtrate);
                  // string ChkOtr="0";
                   if (ChkOtrate == "1")
                   {
                       ChkOt.Checked = true;
                   }
                    TxtOTRate.Text = SelectDtData.Rows[i]["OTRate"].ToString();
                    TxtRevNo.Text = SelectDtData.Rows[i]["RevNo"].ToString();
                    if (SelectDtData.Rows[i]["RevDate"].ToString() == "01/01/1900" || SelectDtData.Rows[i]["RevDate"] == DBNull.Value)
                    {
                        TxtRevisionDate.Text = "";
                    }
                    else
                    {
                        TxtRevisionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RevDate"].ToString()).ToString("dd/MM/yyyy");
                    }
                    //if (TxtRevNo.Text == "")
                    //{
                    //    TxtRevisionDate.Text = "01/01/1900";
                    //}
                    TxtIFSCNo.Text = SelectDtData.Rows[i]["IFSCNo"].ToString();
                    //TxtBloodGrp.Text = SelectDtData.Rows[i]["BloodGroup"].ToString();
                    CmbBloodGrp.Text = SelectDtData.Rows[i]["BloodGroup"].ToString();
                    TxtPanNo.Text = SelectDtData.Rows[i]["PANCardNo"].ToString();
                    TxtShiftCode.Text = SelectDtData.Rows[i]["ShiftCode"].ToString();
                    TxtShiftName.Text = SW.SWGetTblFld("ShiftName", "Tbl_Shift", "ShiftCode", TxtShiftCode.Text, "", "", "", "");
                    if (Convert.ToString(SelectDtData.Rows[i]["StartTime"]) != "")
                    {
                        TxtStartTime.Text = Convert.ToDateTime(SelectDtData.Rows[i]["StartTime"]).ToString("HH:mm");
                    }
                    else
                    {
                        TxtStartTime.Clear();
                    }
                    if (Convert.ToString(SelectDtData.Rows[i]["EndTime"]) != "")
                    {
                        TxtEndTime.Text = Convert.ToDateTime(SelectDtData.Rows[i]["EndTime"]).ToString("HH:mm");
                    }
                    else
                    {
                        TxtEndTime.Clear();
                    }
                    if (Convert.ToString(SelectDtData.Rows[i]["TotalHrs"]) != "")
                    {
                        TxtWorkingHours.Text = Convert.ToDateTime(SelectDtData.Rows[i]["TotalHrs"]).ToString("HH:mm");
                    }
                    else
                    {
                        TxtWorkingHours.Clear();
                    }
                    TxtUANNO.Text = SelectDtData.Rows[i]["UANNO"].ToString();
                    TxtBankBranch.Text = SelectDtData.Rows[i]["BranchName"].ToString();
                    TxtWorkingCode.Text = SelectDtData.Rows[i]["WorkingLocation"].ToString();
                    TxtWorkingName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtWorkingCode.Text);
                    if (CmbType.Text == "CONTRACT")
                    {
                        LblVendor.Enabled = true;
                        TxtCtCode.Enabled = true;
                        TxtVendorCode.Enabled = true;
                        TxtVendorName.Enabled = true;
                        TxtCtCode.Text = SelectDtData.Rows[0]["ContractCode"].ToString();
                        TxtVendorCode.Text = SW.SWGet_Name("VendorCode", "Tbl_ContractWorker", "ContractCode", TxtCtCode.Text);
                        TxtVendorName.Text = SW.SWGet_Name("VendorName", "Tbl_ContractWorker", "VendorCode", TxtVendorCode.Text);
                    }
                    else
                    {
                        LblVendor.Enabled = false;
                        TxtCtCode.Enabled = false;
                        TxtVendorCode.Enabled = false;
                        TxtVendorName.Enabled = false;
                    }
                    TxtBussine.Text = SelectDtData.Rows[i]["BusinessVertical"].ToString();
                    TxtReportTo.Text = SelectDtData.Rows[i]["ReportTo"].ToString();
                    TxtOTDivisible.Text = SelectDtData.Rows[i]["OTDivisible"].ToString();
                    CmbOTType.Text =SelectDtData.Rows[i]["OTType"].ToString();
                    cmbPFreq.Text = SelectDtData.Rows[i]["PFreq"].ToString();
                    cmbESIreq.Text = SelectDtData.Rows[i]["ESIReq"].ToString();
                    string Roration = SelectDtData.Rows[i]["RotationalShift"].ToString();
                    if (Roration == "1")
                    {
                        ChkRotational.Checked = true;
                    }
                }
                isFormLoading = false;

                // 🔥 now ONLY user click-ku event work aagum
                CheckWeekly.CheckedChanged -= CheckWeekly_CheckedChanged;
                CheckWeekly.CheckedChanged += CheckWeekly_CheckedChanged;

            }
        }



        public void DisplayPayElementTable(String EmployeeCode, String RevisionNo, String Type)
        {
            //DataTable SelectDtData = new DataTable();
            //SelectDtData = BL.SelectEmployeeMaster(EmployeeCode, RevisionNo, Type);
            //if (SelectDtData.Rows.Count > 0)
            //{
            //    for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //    {
            //        TxtRevNo.Text = SelectDtData.Rows[i]["RevisionNo"].ToString();
            //        if (SelectDtData.Rows[i]["RevisionDate"].ToString() == "")
            //        {
            //            TxtRevDate.Text = "";
            //        }
            //        else
            //        {
            //            TxtRevisionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RevisionDate"].ToString()).ToString("dd/MM/yyyy");
            //        }
            //        if (TxtRevNo.Text == "0")
            //        {
            //            TxtRevisionDate.Text = "";
            //        }
            //    }
            //}
        }

         

        public void DisplayRelationTable(String EmployeeCode, String Type)
        {
            String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);
            GrdRelations.Rows.Clear();
            DataTable SelectDtData1 = new DataTable();
            SelectDtData1 = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);



            for (int i = 0; i <= SelectDtData1.Rows.Count - 1; i++)
            {
                GrdRelations.Rows.Add();
                GrdRelations.Rows[i].Cells[0].Value = SelectDtData1.Rows[i]["RelationType"].ToString();
                GrdRelations.Rows[i].Cells[1].Value = SelectDtData1.Rows[i]["RelationName"].ToString();
                
                
                if (SelectDtData1.Rows[i]["Dob"].ToString() == "01/01/1900" || SelectDtData1.Rows[i]["Dob"]==DBNull.Value)
                {
                    //if (Convert.ToDateTime(SelectDtData1.Rows[i]["Dob"]).ToString("dd/MM/yyyy") == "")
                    //{
                        GrdRelations.Rows[i].Cells[2].Value = "";
                 }
                else
                {
                    GrdRelations.Rows[i].Cells[2].Value = Convert.ToDateTime(SelectDtData1.Rows[i]["Dob"]).ToString("dd/MM/yyyy");
                }

                    GrdRelations.Rows[i].Cells[3].Value = SelectDtData1.Rows[i]["Age"].ToString();
                    GrdRelations.Rows[i].Cells[4].Value = SelectDtData1.Rows[i]["ContactNo"].ToString();

                    if (Convert.ToString(SelectDtData1.Rows[i]["EmercencyContact"]) == "1")
                    {
                        GrdRelations.Rows[i].Cells[5].Value = true;
                    }
                }
            //}
           
        }


        public void DisplayQualificTable(String EmployeeCode, String Type)
        {
            GrdQualification.Rows.Clear();
            String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);
            for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
            {
                GrdQualification.Rows.Add();
                GrdQualification.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["Qualification"];
                GrdQualification.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["University"];
                GrdQualification.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["Institution"];
                GrdQualification.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["YearOfPasing"];
                GrdQualification.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["Per"];
            }


            //GrdQualification.Rows.Clear();

            //// Step 2: Ensure the DataGridView is ready
            //GrdQualification.ReadOnly = false;
            //GrdQualification.VirtualMode = false;
            //GrdQualification.Visible = true;
            //GrdQualification.BringToFront();

            //// Step 3: Add columns if they don't exist
            //if (GrdQualification.Columns.Count == 0)
            //{
            //    GrdQualification.Columns.Add("Qualification", "Qualification");
            //    GrdQualification.Columns.Add("University", "University");
            //    GrdQualification.Columns.Add("Institution", "Institution");
            //    GrdQualification.Columns.Add("YearOfPasing", "Year Of Passing");
            //    GrdQualification.Columns.Add("Per", "Percentage");
            //}

            //// Step 4: Get the EmployeeCode from your SW function
            //string EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);

            //// Step 5: Fetch the qualification data
            //DataTable SelectDtData = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);

            //// Step 6: Fill the DataGridView
            //for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //{
            //    GrdQualification.Rows.Add();

            //    GrdQualification.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["Qualification"] != DBNull.Value
            //        ? SelectDtData.Rows[i]["Qualification"].ToString() : string.Empty;

            //    GrdQualification.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["University"] != DBNull.Value
            //        ? SelectDtData.Rows[i]["University"].ToString() : string.Empty;

            //    GrdQualification.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["Institution"] != DBNull.Value
            //        ? SelectDtData.Rows[i]["Institution"].ToString() : string.Empty;

            //    GrdQualification.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["YearOfPasing"] != DBNull.Value
            //        ? SelectDtData.Rows[i]["YearOfPasing"].ToString() : string.Empty;

            //    GrdQualification.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["Per"] != DBNull.Value
            //        ? SelectDtData.Rows[i]["Per"].ToString() : string.Empty;
            //}

            //// Step 7: Refresh to make sure data is rendered
            //GrdQualification.Refresh();

        }





        //public void DisplayQualificTable(string EmployeeCode, string Type)
        //{
        //    // Clear existing data and unbind any data source first
        //    GrdQualification.DataSource = null;
        //    GrdQualification.Rows.Clear();

        //    //// ✅ Ensure columns exist (only do this once)
        //    //if (GrdQualification.Columns.Count == 0)
        //    //{
        //    //    GrdQualification.ColumnCount = 5;
        //    //    GrdQualification.Columns[0].Name = "Qualification";
        //    //    GrdQualification.Columns[1].Name = "University";
        //    //    GrdQualification.Columns[2].Name = "Institution";
        //    //    GrdQualification.Columns[3].Name = "YearOfPasing";
        //    //    GrdQualification.Columns[4].Name = "Per";
        //    //}

        //    // Get EmployeeCode
        //    string EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);

        //    // Get data from DB
        //    DataTable SelectDtData = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);

        //    // If no data, just return
        //    if (SelectDtData == null || SelectDtData.Rows.Count == 0)
        //        return;

        //    // Fill grid row by row
        //    foreach (DataRow row in SelectDtData.Rows)
        //    {
        //        int newRowIndex = GrdQualification.Rows.Add();
        //        GrdQualification.Rows[newRowIndex].Cells[0].Value = row["Qualification"];
        //        GrdQualification.Rows[newRowIndex].Cells[1].Value = row["University"];
        //        GrdQualification.Rows[newRowIndex].Cells[2].Value = row["Institution"];
        //        GrdQualification.Rows[newRowIndex].Cells[3].Value = row["YearOfPasing"];
        //        GrdQualification.Rows[newRowIndex].Cells[4].Value = row["Per"];
        //    }

        //    // Optional: auto size columns to fit data
        //    GrdQualification.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
        //}





        public void VendorDetails()
        {
            GrdEmployee .Rows.Clear();
            //String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(TextVendorCode.Text, "", "VendorDetails");
            for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
            {
                GrdEmployee.Rows.Add();
                GrdEmployee.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["SwapCardNo"];
                GrdEmployee.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["EmployeeName"];
                GrdEmployee.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["DesignationCode"];
                GrdEmployee.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["DepartmentCode"];
                GrdEmployee.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["RevisionNo"];


            }
        }







        public void DisplayProgram(String EmployeeCode, String Type)
        {
            GrdProgramCert.Rows.Clear();
            String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);
            for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
            {
                GrdProgramCert.Rows.Add();
                GrdProgramCert.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ProgramCode"];
                GrdProgramCert.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["ProgramName"];
               
            }
        }


        public void DisplayPayelement(String EmployeeCode, String Type)
        {
           // GrdQualification.Rows.Clear();
            GrdPayElementMap.Rows.Clear();
            String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);
            for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
            {
                    GrdPayElementMap.Rows.Add();
                    GrdPayElementMap.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ElementCode"].ToString();
                    GrdPayElementMap.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", SelectDtData.Rows[i]["ElementCode"].ToString());
                    GrdPayElementMap.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["PercentageOrAmount"].ToString();
                    GrdPayElementMap.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
                    GrdPayElementMap.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["MonthOrDaily"].ToString();
                    GrdPayElementMap.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["TotalOrWorkedDays"].ToString();
                    GrdPayElementMap.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["Applicaple"].ToString();
                    String Chk = SelectDtData.Rows[i]["Revised"].ToString();
                    if (Chk == "0")
                    {
                        GrdPayElementMap.Rows[i].Cells[7].Value = false;
                    }
                    else if (Chk == "1")
                    {
                        GrdPayElementMap.Rows[i].Cells[7].Value = true;
                    }
                    GrdPayElementMap.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["PreAmount"].ToString();



                string maxRevNo = "";
                DataTable dtMaxRev = new DataTable();
                dtMaxRev = BL.SelectEmployeeMaster(TxtEmployeeCode.Text, "", "MaxRevPayEls");
                if (dtMaxRev.Rows.Count > 0)
                {
                    maxRevNo = dtMaxRev.Rows[0]["RevisionNo"].ToString();
                }
                //string amounts;
                //amounts = SW.SWGet_NameThree("Amount", "Tbl_PayElementMapRev", "ElementCode", Convert.ToString(GrdPayElementMap.Rows[i].Cells[0].Value), "EmployeeCode", TxtEmployeeCode.Text, "RevisionNo", maxRevNo); //Convert.ToString(GrdEmployee.CurrentRow.Cells[4].Value));
                //if (amounts == "")
                //{
                //    GrdPayElementMap.Rows[i].Cells[3].Value = 0.00;
                //}
                //else
                //{

                //    GrdPayElementMap.Rows[i].Cells[3].Value = Convert.ToDouble(amounts); ;
                //}
                //GrdPayElementMap.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["MonthlyDaily"].ToString();
                //GrdPayElementMap.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["DaysWorked"].ToString();


            }
            ChkRevision.Visible = true;
        }



        public void DisplayExpTable(String EmployeeCode, String Type)
        {
            GrdExperience.Rows.Clear();
            String EmployeeCode1 = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", EmployeeCode);
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectEmployeeMaster(EmployeeCode1, "", Type);
            for (int i = 0; i <= SelectDtData.Rows.Count - 1; i++)
            {
                GrdExperience.Rows.Add();
                GrdExperience.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["Experience"];
                GrdExperience.Rows[i].Cells[1].Value = SelectDtData.Rows[i]["Desgination"];
                GrdExperience.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["FromDate"];
                GrdExperience.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["ToDate"];
                GrdExperience.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["ExpYear"];
                GrdExperience.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["ExpMonth"];             
            }
            CalculateTotalExperience();
        }


        public void DisplayDtTable(String ElementCode, String RevisionNo, String Type)
        {
            //GrdPayElementMap.Rows.Clear();
            //DataTable SelectDtData = new DataTable();
            //SelectDtData = BL.SelectEmployeeMaster(ElementCode, RevisionNo, "SelectDt");
            //if (SelectDtData.Rows.Count > 0)
            //{
            //    //for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //    //{
            //    //    GrdPayElementMap.Rows.Add();
            //    //}
            //    for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //    {
            //        GrdPayElementMap.Rows.Add();
            //        GrdPayElementMap.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["ElementCode"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", SelectDtData.Rows[i]["ElementCode"].ToString());
            //        GrdPayElementMap.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["PercentageOrAmount"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["MonthOrDaily"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["TotalOrWorkedDays"].ToString();
            //        //GrdPayElementMap.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["Applicaple"].ToString();
            //        String Chk = SelectDtData.Rows[i]["Revised"].ToString();
            //        if (Chk == "0")
            //        {
            //            GrdPayElementMap.Rows[i].Cells[7].Value = false;
            //        }
            //        else if (Chk == "1")
            //        {
            //            GrdPayElementMap.Rows[i].Cells[7].Value = true;
            //        }
            //        GrdPayElementMap.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["PreAmount"].ToString();
            //        //TxtRevisionNo.Text = SelectDtData.Rows[i]["RevisionNo"].ToString();
            //        //if (SelectDtData.Rows[i]["RevisionDate"].ToString() == "")
            //        //{
            //        //    TxtRevisionDate.Text = "";
            //        //}
            //        //else
            //        //{
            //        //    TxtRevisionDate.Text = Convert.ToDateTime(SelectDtData.Rows[i]["RevisionDate"].ToString()).ToString("dd/MM/yyyy");
            //        //}
            //        //if (TxtRevisionNo.Text == "0")
            //        //{
            //        //    TxtRevisionDate.Text = "";
            //        //}
            //    }
            //    ChkRevision.Visible = true;
            //}
        }

        private void FillGrid()
        {
            GrdEmployee.DataSource = null;
            //GrdEmployee.Rows.Clear();
            GrdEmployee.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            String StrSql = "";
            if (ChkResign.Checked == true)
            {
                //StrSql = "Select  a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,a.EmployeeType  from Tbl_EmployeeMasterRev a,(select EmployeeCode,max(RevisionNo) RevisionNo  from Tbl_EmployeeMasterRev  Group by  EmployeeCode)as b where a.EmployeeCode=b.EmployeeCode and a.RevisionNo=b.RevisionNo  And a.WorkingStatus='Resign'";

                StrSql = "Select  a.EmployeeCode,a.EmployeeName,a.DesignationCode,c.DesignationName,a.DepartmentCode,d.DepartmentName,a.RevisionNo,a.EmployeeType  from Tbl_EmployeeMasterRev a,(select EmployeeCode,max(RevisionNo) RevisionNo from Tbl_EmployeeMasterRev  Group by  EmployeeCode)as b,Tbl_DesignationMaster c,Tbl_DepartmentMaster d where a.EmployeeCode=b.EmployeeCode and a.RevisionNo=b.RevisionNo and a.DesignationCode=c.DesignationCode and a.DepartmentCode=d.DepartmentCode and a.WorkingStatus='Resign'";


                cmd = new SqlCommand(StrSql, con);
                TheReader = cmd.ExecuteReader();
                int row = 0;
                if (TheReader.HasRows)
                {

                    //DataTable dt = new DataTable();
                    //dt.Load(TheReader);

                    //GrdEmployee.AutoGenerateColumns = false;
                    //GrdEmployee.DataSource = dt;
                    //SW.SWRowHeaderNo(GrdEmployee);

                    GrdEmployee.Rows.Clear();
                    while (TheReader.Read())
                    {
                        
                        GrdEmployee.Rows.Add();
                       // GrdEmployee.Rows[row].Cells[0].Value = TheReader["EmployeeCode"].ToString();
                        GrdEmployee.Rows[row].Cells[0].Value = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", TheReader["EmployeeCode"].ToString());

                        GrdEmployee.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
                        GrdEmployee.Rows[row].Cells[2].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TheReader["DesignationCode"].ToString());
                        GrdEmployee.Rows[row].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                        GrdEmployee.Rows[row].Cells[4].Value = TheReader["RevisionNo"].ToString();
                        GrdEmployee.Rows[row].Cells[5].Value = TheReader["EmployeeType"].ToString();
                        row += 1;
                    }
                }
                else
                {
                    GrdEmployee.DataSource = dt;
                    GrdEmployee.Refresh();
                }
            }
            else
            {
                if (ChkResign.Checked == false)
                {
                    GrdEmployee.DataSource = null;
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectEmployeeMaster("", "", "Fill");
                   // if (Dt.Rows.Count > 0)
                    if (Dt != null && Dt.Rows.Count > 0)
                    {
                        //GrdEmployee.AutoGenerateColumns = false;
                        //GrdEmployee.DataSource = Dt;
                        //SW.SWRowHeaderNo(GrdEmployee);

                        for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            GrdEmployee.Rows.Add();
                            GrdEmployee.Rows[i].Cells[0].Value = Dt.Rows[i]["SwapCardNo"].ToString();
                            GrdEmployee.Rows[i].Cells[1].Value = Dt.Rows[i]["EmployeeName"].ToString();
                            GrdEmployee.Rows[i].Cells[2].Value = Dt.Rows[i]["DesignationName"].ToString();
                            GrdEmployee.Rows[i].Cells[3].Value = Dt.Rows[i]["DepartmentName"].ToString();
                            GrdEmployee.Rows[i].Cells[4].Value = Dt.Rows[i]["RevNo"].ToString();
                            GrdEmployee.Rows[i].Cells[5].Value = Dt.Rows[i]["EmployeeType"].ToString();

                        }
                        //SW.SWRowHeaderNo(GrdEmployee);

                    }



                    //if (Dt.Rows.Count > 0)
                    //{

                    //    GrdEmployee.AutoGenerateColumns = false;
                    //    GrdEmployee.DataSource = Dt;
                    //    SW.SWRowHeaderNo(GrdEmployee);


                    //}
                }
            }
        }

        private void TxtPreviousExperiencedYears_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPreviousExperiencedMonths_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedYears_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCurrentExperiencedMonths_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CalculateTotalExperience();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalculateTotalExperience()
        {
            if (TxtPreviousExperiencedYears.Text == "")
                TxtPreviousExperiencedYears.Text = "0";
            if (TxtPreviousExperiencedMonths.Text == "")
                TxtPreviousExperiencedMonths.Text = "0";
            if (TxtCurrentExperiencedYears.Text == "")
                TxtCurrentExperiencedYears.Text = "0";
            if (TxtCurrentExperiencedMonths.Text == "")
                TxtCurrentExperiencedMonths.Text = "0";
            int IntTotalMonths = 0, IntToalYear = 0, IntYearFromMonth = 0; 
            IntTotalMonths = Convert.ToInt16(TxtPreviousExperiencedMonths.Text) + Convert.ToInt16(TxtCurrentExperiencedMonths.Text);
            if (IntTotalMonths > 11)
            {
                IntYearFromMonth = IntTotalMonths / 12;
                IntTotalMonths = IntTotalMonths % 12;
            }
            IntToalYear = Convert.ToInt16(TxtPreviousExperiencedYears.Text) + Convert.ToInt16(TxtCurrentExperiencedYears.Text) + IntYearFromMonth;
            TxtExperiencedYears.Text = IntToalYear.ToString();
            TxtExperiencedMonths.Text = IntTotalMonths.ToString();
            
        }
        
        private void CmbCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            AutoEmployeeCode();
        }

        private void CmbSCategory_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbSCategory.Text!="")
                {
                    TxtSEmployeeCode.Clear();

                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                        else
                        {
                          ////  StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                          //  StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = '" + TxtSEmployeeCode.Text + "')";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                      "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = '" + TxtSEmployeeCode.Text + "')";
                        }
                        else
                        {
                        ////    StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                        //    StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                      "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                      "AND a.WorkingStatus = 'Active' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = '" + TxtSEmployeeCode.Text + "')";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                        else
                        {
                        ////    StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                        //    StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                    }
                    else if (TxtSDesignationCode.Text != "" && TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                            ////StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            //StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                     "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                        else
                        {
                        ////    StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                        //    StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DesignationCode='" + TxtSDesignationCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.DesignationCode = '" + TxtSDesignationCode.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.WorkingStatus = 'Active' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text == "" && TxtSDepartmentCode.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                        ////    StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        //    StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                        else
                        {
                       ////     StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                       //     StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.WorkingStatus = 'Active' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text != "" && TxtSDepartmentCode.Text == "")
                    {
                        if (ChkResign.Checked == true)
                        {
                         ////   StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                         //   StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = '" + TxtSEmployeeCode.Text + "')";
                        }
                        else
                        {
                        ////    StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Active'";
                        //    StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                     "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                     "WHERE a.DesignationCode = b.DesignationCode " +
                                     "AND a.DepartmentCode = c.DepartmentCode " +
                                     "AND b.DepartmentCode = c.DepartmentCode " +
                                     "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                     "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                     "AND a.WorkingStatus = 'Active' " +
                                     "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = '" + TxtSEmployeeCode.Text + "')";
                        }
                    }
                    else if (TxtSDesignationCode.Text == "" && TxtSEmployeeCode.Text != "" && CmbSCategory.Text != "")
                    {
                        if (ChkResign.Checked == true)
                        {
                        ////    StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                        //    StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                        }
                        else
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' and a.EmployeeCode='" + TxtSEmployeeCode.Text + "'and a.DepartmentCode='" + TxtSDepartmentCode.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.EmployeeCode = '" + TxtSEmployeeCode.Text + "' " +
                                      "AND a.DepartmentCode = '" + TxtSDepartmentCode.Text + "' " +
                                      "AND a.WorkingStatus = 'Active' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE EmployeeCode = a.EmployeeCode)";
                      
                        }
                    }
                    else
                    {
                        if (ChkResign.Checked == true)
                        {
                       ////  StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "'";
                       //     StrSql = "Select Distinct a.SwapCardNo,a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Resign'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeCode, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a, Tbl_DesignationMaster b, Tbl_DepartmentMaster c " +
                                      "WHERE a.DesignationCode = b.DesignationCode " +
                                      "AND a.DepartmentCode = c.DepartmentCode " +
                                      "AND b.DepartmentCode = c.DepartmentCode " +
                                      "AND a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.WorkingStatus = 'Resign' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                     
                        }
                        else
                        {
                           //// StrSql = "Select Distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                           // StrSql = "Select Distinct a.SwapCardNo,a.EmployeeName,a.DesignationCode,a.DepartmentCode,a.RevisionNo,b.DesignationName,c.DepartmentName From Tbl_EmployeeMasterRev a ,Tbl_DesignationMaster b,Tbl_DepartmentMaster c where a.DesignationCode=b.DesignationCode and a.DepartmentCode=c.DepartmentCode and b.DepartmentCode=c.DepartmentCode and a.EmployeeCategory='" + CmbSCategory.Text + "' And a.WorkingStatus='Active'";
                            StrSql = "SELECT a.SwapCardNo, a.EmployeeName, a.DesignationCode, a.DepartmentCode, a.RevisionNo, b.DesignationName, c.DepartmentName " +
                                      "FROM Tbl_EmployeeMasterRev a " +
                                      "JOIN Tbl_DesignationMaster b ON a.DesignationCode = b.DesignationCode " +
                                      "JOIN Tbl_DepartmentMaster c ON a.DepartmentCode = c.DepartmentCode AND b.DepartmentCode = c.DepartmentCode " +
                                      "WHERE a.EmployeeCategory = '" + CmbSCategory.Text + "' " +
                                      "AND a.WorkingStatus = 'Active' " +
                                      "AND a.RevisionNo = (SELECT MAX(RevisionNo) FROM Tbl_EmployeeMasterRev WHERE SwapCardNo = a.SwapCardNo)";
                     
                        }
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    //if (TheReader.HasRows)
                    //{

                        //DataTable dt1 = new DataTable();
                        //dt1.Load(TheReader);
                        //GrdEmployee.AutoGenerateColumns = false;
                        //GrdEmployee.DataSource = dt1;
                        //SW.SWRowHeaderNo(GrdEmployee);
                        GrdEmployee.Rows.Clear();
                        while (TheReader.Read())
                        {
                            GrdEmployee.Rows.Add();
                            GrdEmployee.Rows[row].Cells[0].Value = TheReader["SwapCardNo"].ToString();
                            GrdEmployee.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
                            GrdEmployee.Rows[row].Cells[2].Value = SW.SWGet_Name("DesignationName", "Tbl_DesignationMaster", "DesignationCode", TheReader["DesignationCode"].ToString());
                            GrdEmployee.Rows[row].Cells[3].Value = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TheReader["DepartmentCode"].ToString());
                            GrdEmployee.Rows[row].Cells[4].Value = TheReader["RevisionNo"].ToString();
                            //GrdEmployee.Rows[row].Cells[5].Value = TheReader["EmployeeType"].ToString();
                            row += 1;
                        }
                    //}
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

        private void TxtSwapCardNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSwapCardNo.Text != "")
                {
                    String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", TxtSwapCardNo.Text);
                    if (EmployeeCode != "" && TxtEmployeeCode.Text != EmployeeCode)
                    {
                        if (SW.ChkRepeatData("Tbl_EmployeeMaster", "SwapCardNo", TxtSwapCardNo.Text) == false)
                        {
                            TxtSwapCardNo.Text = "";
                            TxtSwapCardNo.Focus();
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

        private void TxtNormalWorkingHours_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWTime(keyascii, TxtWorkingHours);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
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

        private void ChkResign_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                CmbSCategory.SelectedIndex = -1;
                TxtSEmployeeCode.Clear();
                TxtSDepartmentCode.Clear();
                TxtSDesignationCode.Clear();
                FillGrid();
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
                TxtSEmployeeCode.Focus();
            }
        }

        private void FrmEmployee_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Employee", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Employee", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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

        private void GrdRelations_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRelations);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRelations_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRelations);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdQualification_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdQualification);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdQualification_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdQualification);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExperience_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdExperience);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdExperience_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdExperience);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ExpSum()
        {

            DateTime dt1;
            DateTime dt2;
            Double SumYear = 0, SumMonth = 0;
            for (int i = 0; i < GrdExperience.Rows.Count - 1; i++)
            {
                dt1 = Convert.ToDateTime(GrdExperience.Rows[i].Cells[2].Value);
                dt2 = Convert.ToDateTime(GrdExperience.Rows[i].Cells[3].Value);
             
                int months = ((dt2.Year - dt1.Year) * 12) + dt2.Month - dt1.Month;
                int years=0;
                if (months > 12)
                {
                    years = months / 12;
                    GrdExperience.Rows[i].Cells[4].Value = years;
                    months = months % 12;
                    GrdExperience.Rows[i].Cells[5].Value = months;
                }
                else
                {
                    GrdExperience.Rows[i].Cells[5].Value = ((dt2.Year - dt1.Year) * 12) + dt2.Month - dt1.Month;
                    GrdExperience.Rows[i].Cells[4].Value = (dt2 - dt1).Days / 365;
                }

                SumYear = Convert.ToDouble(GrdExperience.Rows[i].Cells[4].Value) + SumYear;
                SumMonth = Convert.ToDouble(GrdExperience.Rows[i].Cells[5].Value) + SumMonth;
            }
            TxtPreviousExperiencedYears.Text = Convert.ToDouble(SumYear).ToString();
            TxtPreviousExperiencedMonths.Text = Convert.ToDouble(SumMonth).ToString();
           
        }
       
        private void GrdExperience_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdExperience.Rows.Count > 0)
                {
                    ExpSum();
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

        private void GrdExperience_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                ExpSum();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenter_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CostCenter");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenter_Enter(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenter_Leave(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenter_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtCostCenter_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCenter");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMobileNo1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else
                {
                    e.Handled = true;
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

        private void TxtMobileNo2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                String txtValue = "1234567890\b";
                if (txtValue.Contains(e.KeyChar.ToString()))
                {

                }
                else
                {
                    e.Handled = true;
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

        private void DTPInterDt_ValueChanged(object sender, EventArgs e)
        {
            TxtInterviewDate.Text = Convert.ToDateTime(DTPInterDt.Text).ToString("dd/MM/yyyy");
        }

        private void GrdRelations_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (Convert.ToString(GrdRelations.CurrentRow.Cells[2].Value) != "" && Convert.ToString(GrdRelations.CurrentRow.Cells[2].Value) != null)
                {
                    DateTime OldDate = Convert.ToDateTime(GrdRelations.CurrentRow.Cells[2].Value);
                    DateTime NewDate = DateTime.Now;
                    TimeSpan Ts = NewDate - OldDate;
                    //int Age = (Ts.Days / 365) + 1;
                    int Age = (Ts.Days / 365) ;
                    GrdRelations.CurrentRow.Cells[3].Value = Age.ToString();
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

        private void TxtEmail1_Validated(object sender, EventArgs e)
        {
            try
            {
                System.Text.RegularExpressions.Regex _EMail = new System.Text.RegularExpressions.Regex(@"^([a-zA-Z0-9_\-\.]+)@((\[[0-9]{1,3}" +
             @"\.[0-9]{1,3}\.[0-9]{1,3}\.)|(([a-zA-Z0-9\-]+\" +
             @".)+))([a-zA-Z]{2,4}|[0-9]{1,3})(\]?)$");
                if (TxtEmail1.Text.Length > 0)
                {
                    if (_EMail.IsMatch(TxtEmail1.Text))
                    {

                    }
                    else
                    {
                        MessageBox.Show("Invaid E-Mail", SW.strCompanyName);
                        TxtEmail1.Clear();
                        TxtEmail1.Focus();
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

        private void CmbType_Enter(object sender, EventArgs e)
        {
            try
            {
                String StrGradeName = "";
                con = SW.SwotConnection();
                con.Open();
                CmbType.Items.Clear();
                cmd = new SqlCommand("select distinct TypeName from Tbl_EmployeeType", con);
                TheReader = cmd.ExecuteReader();
                CmbType.Items.Clear();
                while (TheReader.Read())
                {
                    StrGradeName = TheReader["TypeName"].ToString();

                    if (StrGradeName != "" && StrGradeName != null)
                    {
                        CmbType.Items.Add(StrGradeName);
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

        private void GrdRelations_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRelations.CurrentRow.Cells[2].Value) != "" && Convert.ToString(GrdRelations.CurrentRow.Cells[2].Value) != null)
                {
                    DateTime OldDate = Convert.ToDateTime(GrdRelations.CurrentRow.Cells[2].Value);
                    DateTime NewDate = DateTime.Now;
                    TimeSpan Ts = NewDate - OldDate;
                    //int Age = (Ts.Days / 365) + 1;
                    int Age = (Ts.Days / 365) ;
                    GrdRelations.CurrentRow.Cells[3].Value = Age.ToString();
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

        private void GrdRelations_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdRelations.CurrentRow.Cells[2].Value) != "" && Convert.ToString(GrdRelations.CurrentRow.Cells[2].Value) != null)
                {

                    DateTime OldDate = Convert.ToDateTime(GrdRelations.CurrentRow.Cells[2].Value);
                    DateTime NewDate = DateTime.Now;
                    TimeSpan Ts = NewDate - OldDate;
                    //int Age = (Ts.Days / 365) + 1;
                    int Age = (Ts.Days / 365) ;
                    GrdRelations.CurrentRow.Cells[3].Value = Age.ToString();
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
        private void ChkOt_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkOt.Checked == true)
            {
                lblOTRate.Visible = true;
                TxtOTRate.Visible = true;
                CheckWeekly.Visible = true;
            }
            else
            {
                lblOTRate.Visible = false;
                TxtOTRate.Visible = false;
                CheckWeekly.Visible = false;
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        TxtRevNo.Visible = true;
                        TxtRevisionDate.Visible = true;

                        int count = 0;
                        SqlConnection con;
                        con = SW.SwotConnection();
                        con.Open();
                        SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_EmployeeMasterRev Where EmployeeCode='" + TxtEmployeeCode.Text + "'", con);
                        SqlDataReader dr;
                        dr = cmd.ExecuteReader();

                        while (dr.Read())
                        {
                            if (dr["RevNo"] == DBNull.Value)
                            {
                                count = 1;
                            }
                            else
                            {
                                count = Convert.ToInt32(dr["RevNo"].ToString());
                                count += 1;
                            }
                        }
                        TxtRevNo.Text = count.ToString();
                        dr.Close();
                        con.Close();
                        TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }

                    else
                    {
                        LblRevNo.Visible = false;
                        TxtRevNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        TxtRevNo.Clear();
                        TxtRevisionDate.Clear();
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

        private void GrdPayElementMap_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
                //try
                //{
                //    if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
                //    {
                //        Callsearch("Element");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                //        FrmV.ShowDialog(this);
                //    }
                //}
                //catch (Exception ex)
                //{
                //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                //    MessageBox.Show(ex.Message.ToString());
                //}
        }

        private void GrdPayElementMap_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
                {
                    LblHelp1.Visible = true;
                }
                if (GrdPayElementMap.RowCount > 1)
                {
                    LblDeleteRow.Visible = true;
                }
                else
                {
                    LblDeleteRow.Visible = false;
                }
                LblInsertRow.Visible = true;
                double dblTotal = 0;
                for (int i = 0; i < GrdPayElementMap.Rows.Count; i++)
                {
                    //if ((GrdPayElementMap.Rows[i].Cells[2].Value.ToString()=="Amount") && (GrdPayElementMap.Rows[i].Cells[0].Value.ToString()!="Salary"))
                    //{
                    //if ((i > 0) && (i < 6))
                    if (i >= 0)
                    {
                        dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[i].Cells[3].Value);
                    }

                }
                txtTotalAmount.Text = dblTotal.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
                LblInsertRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdPayElementMap_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPayElementMap.CurrentCell.ColumnIndex == 3)
                {
                    for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
                    {
                        String PERCENTAGE = Convert.ToString(GrdPayElementMap.CurrentRow.Cells[2].Value);
                        Double Per = Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[3].Value);
                        if (PERCENTAGE == "Percentage" && Per > 100.00)
                        {
                            MessageBox.Show("Percentage should be less than 100", CompanyName);
                            GrdPayElementMap.CurrentRow.Cells[3].Value = 0.00;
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

        private void GrdPayElementMap_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdPayElementMap, 0, 13);
            //    }
            //    if (e.KeyCode == Keys.F1)
            //    {
            //        if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
            //        {
            //            Callsearch("Element");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else if (e.KeyCode == Keys.F2)
            //    {
            //        SW.STRowDelete(GrdPayElementMap);
            //    }
            //    else if (e.KeyCode == Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdPayElementMap.Rows.Insert(GrdPayElementMap.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdPayElementMap);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdPayElementMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (GrdPayElementMap.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Element");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdPayElementMap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtShiftName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Shift");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Shift");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtShiftName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtStartTime_TextChanged(object sender, EventArgs e)
        {
            try
            {
                S1.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEndTime_TextChanged(object sender, EventArgs e)
        {
            try
            {
                S2.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkingHours_TextChanged(object sender, EventArgs e)
        {
            try
            {
                S3.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void EmployeeTabControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            SalaryCalc();
        }

        private void SalaryCalc()
        {
            double dblTotal = 0;
            for (int i = 0; i < GrdPayElementMap.Rows.Count; i++)
            {
                //if ((GrdPayElementMap.Rows[i].Cells[2].Value.ToString()=="Amount") && (GrdPayElementMap.Rows[i].Cells[0].Value.ToString()!="Salary"))
                //{
               // if ((i > 0) && (i < 6))
                    if (i >= 0) 
                {
                    dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[i].Cells[3].Value);
                }

            }
            txtTotalAmount.Text = dblTotal.ToString();
        }

        private void TxtVendorCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtVendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text == "CONTRACT")
                {
                    TxtVendorCode.Enabled = true;
                    TxtCtCode.Enabled = true;
                    TxtVendorName.Enabled = true;
                }
                else
                {
                    TxtVendorCode.Enabled = false;
                    TxtCtCode.Enabled = false;
                    TxtVendorName.Enabled = false;
                    TxtVendorCode.Clear();
                    TxtCtCode.Clear();
                    TxtVendorName.Clear();
                }
                AutoEmployeeCode();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVendorCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtVendorName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void DTPInterDt_Validated(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(TxtInterviewDate.Text))
            {
                if (!string.IsNullOrEmpty(TxtDateOfBirth.Text))
                {
                    if (SW.EntryDtChkGrt("Date Of Birth", Convert.ToDateTime(TxtInterviewDate.Text), Convert.ToDateTime(TxtDateOfBirth.Text), "Interview Date") == false)
                    {
                        TxtInterviewDate.Text = "";
                        TxtInterviewDate.Focus();
                    }
                }
            }
            if (TxtInterviewDate.Text != "")
            {
                if (TxtInterviewDate.Text.Length < 10)
                {
                    SW.IsDate(TxtInterviewDate.Text);
                    TxtInterviewDate.Clear();
                    TxtInterviewDate.Focus();
                }
                else
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Interview Date", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Date Of Joining") == false)
                        {
                            TxtInterviewDate.Text = "";
                            TxtInterviewDate.Focus();
                        }
                    }
                    if (TxtDateOfResign.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Interview Date") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    if (TxtDateOfResign.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Join") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                }
            }
            ValidDate();
        }

        private void TxtWorkingName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("WorkingLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkingName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkingName_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp5.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkingName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("WorkingLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkingName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("WorkingLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        //public void PassValue(string strValue)
        //{
        //   strValue = TxtEmployeeCode.Text;
        //}
        private void button1_Click(object sender, EventArgs e)
        {
            EmpClass.Ecode = TxtEmployeeCode.Text;
            EmpClass.EName = TxtEmployeeName.Text;
            FrmPayElementMapp payelement = new FrmPayElementMapp();
            payelement.Show();
            payelement.BringToFront();
           
            }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtDateOfJoin.Text != "")
            {
                if (SW.ValidateLeafYear(TxtDateOfJoin) == false)
                {
                    if (SW.EntryDtChk("Date Of Join", Convert.ToDateTime(TxtDateOfBirth.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Birth") == false)
                    {
                        TxtDateOfJoin.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtDateOfJoin.Clear();
                }
                ValidDate();
            }
        }

        private void TxtDateOfJoin_Validated(object sender, EventArgs e)
        {
            if (TxtDateOfJoin.Text != "")
            {
                if (SW.ValidateLeafYear(TxtDateOfJoin) == false)
                {
                    if (SW.EntryDtChk("Date Of Join", Convert.ToDateTime(TxtDateOfBirth.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Birth") == false)
                    {
                        TxtDateOfJoin.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtDateOfJoin.Clear();
                }
            }
        }

        private void TxtDateOfBirth_Validated(object sender, EventArgs e)
        {
            if (TxtDateOfJoin.Text != "")
            {
                if (SW.ValidateLeafYear(TxtDateOfJoin) == false)
                {
                    if (SW.EntryDtChk("Date Of Join", Convert.ToDateTime(TxtDateOfBirth.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Birth") == false)
                    {
                        TxtDateOfJoin.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtDateOfJoin.Clear();
                }
            }
            ValidDate();
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtInterviewDate_Validated(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(TxtInterviewDate.Text))
            {
                if (!string.IsNullOrEmpty(TxtDateOfBirth.Text))
                {
                    if (SW.EntryDtChkGrt("Date Of Birth", Convert.ToDateTime(TxtInterviewDate.Text), Convert.ToDateTime(TxtDateOfBirth.Text), "Interview Date") == false)
                    {
                        TxtInterviewDate.Text = "";
                        TxtInterviewDate.Focus();
                    }
                }
            }
        }

        private void TxtOTDivisible_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                  && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                  && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                  && e.KeyChar != '9' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void TxtOTDivisible_TextChanged(object sender, EventArgs e)
        {
            if (TxtOTDivisible.Text != "")
            {
                int hours = (Convert.ToInt16(TxtOTDivisible.Text) - Convert.ToInt16(TxtOTDivisible.Text) % 60) / 60;
                TxtOTHours.Text = "" + hours + ":" + (Convert.ToInt16(TxtOTDivisible.Text) - hours * 60);
            }
        }

        private void TxtOTDivisible_Validated(object sender, EventArgs e)
        {
            if (TxtOTDivisible.Text == "")
            {
                TxtOTDivisible.Text = "0";
            }
        }

        private void ValidDate()
        {
            if (!string.IsNullOrEmpty(TxtInterviewDate.Text))
            {
                if (!string.IsNullOrEmpty(TxtDateOfBirth.Text))
                {
                    if (SW.EntryDtChkGrt("Date Of Birth", Convert.ToDateTime(TxtInterviewDate.Text), Convert.ToDateTime(TxtDateOfBirth.Text), "Interview Date") == false)
                    {
                        TxtInterviewDate.Text = "";
                        TxtInterviewDate.Focus();
                    }
                }
            }
            if (TxtInterviewDate.Text != "")
            {
                if (TxtInterviewDate.Text.Length < 10)
                {
                    SW.IsDate(TxtInterviewDate.Text);
                    TxtInterviewDate.Clear();
                    TxtInterviewDate.Focus();
                }
                else
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Interview Date", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Date Of Joining") == false)
                        {
                            TxtInterviewDate.Text = "";
                            TxtInterviewDate.Focus();
                        }
                    }
                    if (TxtDateOfResign.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Interview Date") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    if (TxtDateOfResign.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Join") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                }
            }

            if (TxtDateOfJoin.Text != "")
            {
                if (SW.ValidateLeafYear(TxtDateOfJoin) == false)
                {
                    if (SW.EntryDtChk("Date Of Join", Convert.ToDateTime(TxtDateOfBirth.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Birth") == false)
                    {
                        TxtDateOfJoin.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtDateOfJoin.Clear();
                }
            }

            if (TxtDateOfJoin.Text != "")
            {
                if (TxtDateOfConfirm.Text != "")
                {
                    if (SW.EntryDtChkGrt("Date Of Join", Convert.ToDateTime(TxtDateOfConfirm.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Confirm") == false)
                    {
                        TxtDateOfJoin.Text = "";
                        TxtDateOfJoin.Focus();
                    }
                }
            }

            if (TxtDateOfJoin.Text != "")
            {
                if (SW.ValidateLeafYear(TxtDateOfJoin) == false)
                {
                    if (SW.EntryDtChk("Date Of Join", Convert.ToDateTime(TxtDateOfBirth.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Birth") == false)
                    {
                        TxtDateOfJoin.Clear();
                    }
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtDateOfJoin.Clear();
                }
            }

            if (TxtInterviewDate.Text != "")
            {
                if (TxtInterviewDate.Text.Length < 10)
                {
                    SW.IsDate(TxtInterviewDate.Text);
                    TxtInterviewDate.Clear();
                    TxtInterviewDate.Focus();
                }
                else
                {
                    if (TxtDateOfJoin.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Interview Date", Convert.ToDateTime(TxtDateOfJoin.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Date Of Joining") == false)
                        {
                            TxtInterviewDate.Text = "";
                            TxtInterviewDate.Focus();
                        }
                    }
                    if (TxtDateOfResign.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtInterviewDate.Text), "Interview Date") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                    if (TxtDateOfResign.Text != "")
                    {
                        if (SW.EntryDtChk("Date Of Resign", Convert.ToDateTime(TxtDateOfResign.Text), Convert.ToDateTime(TxtDateOfJoin.Text), "Date Of Join") == false)
                        {
                            TxtDateOfResign.Text = "";
                            TxtDateOfResign.Focus();
                        }
                    }
                }
            }

        }

        private void cmbPFreq_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbPFreq.Text == "Yes")
            {
                TxtPFNo.Enabled = true;
            }
            else
            {
                TxtPFNo.Text = "";
                TxtPFNo.Enabled = false;
            }
        }

        private void cmbESIreq_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cmbESIreq .Text == "Yes")
            {
                txtESINo.Enabled = true;
            }
            else
            {
                txtESINo.Text = "";
                txtESINo.Enabled = false;
            }
        }

        private void FillInnerGrid(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtData7")
            {
                //FlxGrdCustItemMap.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData7.Rows[inti]["EmployeeCode"].ToString() == (TxtInnerPartCode.Text)))
                    {

                        FlexDwgExcel.Rows.Count += 1;
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["DocNo"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DocUpload"]);

                        intr += 1;

                    }
                }
            }
            // }
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            groupBox6.Visible = true;
            groupBox6.BringToFront();
            TxtInnerPartCode.Text = TxtEmployeeCode.Text;
            TxtInnerPartName.Text = TxtEmployeeName.Text;
            FlexDwgExcel.Rows.Count = 1;



            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;
                    fileName = fileName.Replace("/", "-");

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\EmployeeMaster";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\EmployeeMaster\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    //if (File == fileName + "." + sps.Last())
                    //{
                    //    try
                    //    {
                    //        System.IO.File.Delete(ExsitFile);
                    //    }
                    //    catch (IOException iox)
                    //    {
                    //        Console.WriteLine(iox.Message);
                    //    }
                    //}
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string ItemCode = TxtInnerPartCode.Text;

                        if ((DtData7.Rows[j - 1]["EmployeeCode"].ToString() == TxtInnerPartCode.Text))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public string FileCopy1(string sourcePath, string itemCode)
        {
            if (string.IsNullOrWhiteSpace(sourcePath))
                return "";

            if (!File.Exists(sourcePath))
                return "";

            string fileName = Path.GetFileName(sourcePath);

            // Network shared folder path
            string destFolder = @"\\192.168.1.58\e\Chirakkal\Attached Documents\EmployeeMaster\";

            // Create folder if not exists
            if (!Directory.Exists(destFolder))
            {
                Directory.CreateDirectory(destFolder);
            }

            // Final network file path
            string finalNetworkPath = Path.Combine(destFolder, fileName);

            // Copy file
            File.Copy(sourcePath, finalNetworkPath, true);

            return finalNetworkPath;   // return UNC path
        }

        private void button4_Click(object sender, EventArgs e)
        {
            //for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            //{
            //    String Path = Convert.ToString(FlexDwgExcel[i, 4]);
            //    string item = TxtInnerPartCode.Text;
            //    FileCopy(Path, item);
            //    FlexDwgExcel[i, 4] = Convert.ToString(UplodeFile);
            //}
            //InnerDataDel(DtData7);
            //DataRow DRowUpload = null;
            //for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            //{
            //    DRow7 = DtData7.NewRow();
            //    DRow7["EmployeeCode"] = TxtInnerPartCode.Text;           
            //    DRow7["DocNo"] = Convert.ToString(FlexDwgExcel[i, 1]);
            //    DRow7["DocUpload"] = Convert.ToString(FlexDwgExcel[i, 4]);

            //    DtData7.Rows.Add(DRow7);
            //    DtAllocate7 = DtData7;
            //}
            //if (Convert.ToString(DtData7.Rows[0]["DocNo"]) != "")
            //{
            //    if (DtData7.Rows.Count > 0)
            //    {

            //        LblAttachment.Visible = true;
            //        LblAttachment.Text = DtData7.Rows.Count + " Attachment Available";
            //        LblAttachment.ForeColor = Color.Green;
            //    }
            //}
            //else
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = "Attachment Not Available";
            //    LblAttachment.ForeColor = Color.Red;
            //}
            //MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            //groupBox6.Visible = false;
            //groupBox6.SendToBack();
            // STEP 1: COPY FILES TO NETWORK LOCATION
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                string sourcePath = Convert.ToString(FlexDwgExcel[i, 4]);
                string item = TxtInnerPartCode.Text;

                // Get network path after copying
                string finalPath = FileCopy1(sourcePath, item);

                // Save network path inside grid
                FlexDwgExcel[i, 4] = finalPath;
            }

            // STEP 2: CLEAR OLD DATA
            InnerDataDel(DtData7);

            // STEP 3: CREATE NEW ROWS WITH NETWORK PATH
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DataRow DRow7 = DtData7.NewRow();

                DRow7["EmployeeCode"] = TxtInnerPartCode.Text;
                DRow7["DocNo"] = Convert.ToString(FlexDwgExcel[i, 1]);
                DRow7["DocUpload"] = Convert.ToString(FlexDwgExcel[i, 4]);  // network UNC path

                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }

            // STEP 4: DISPLAY LABEL STATUS
            if (DtData7.Rows.Count > 0 && Convert.ToString(DtData7.Rows[0]["DocNo"]) != "")
            {
                LblAttachment.Visible = true;
                LblAttachment.Text = DtData7.Rows.Count + " Attachment Available";
                LblAttachment.ForeColor = Color.Green;
            }
            else
            {
                LblAttachment.Visible = true;
                LblAttachment.Text = "Attachment Not Available";
                LblAttachment.ForeColor = Color.Red;
            }

            // STEP 5: CONFIRMATION MESSAGE
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);

            groupBox6.Visible = false;
            groupBox6.SendToBack();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            groupBox6.Visible = false;
            FlexDwgExcel.Rows.Count = 1;
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 2)
            {
                if (Convert.ToString(TxtInnerPartCode.Text) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog();
                    if (result == DialogResult.OK)
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        FlexDwgExcel[selectedRow, 4] = file;
                        FileExtension = Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 4]));
                    }
                }
            }
            if (FlexDwgExcel.ColSel == 3)
            {
                if (Convert.ToString(TxtInnerPartCode.Text) != "")
                {
                    if (Convert.ToString(FlexDwgExcel[selectedRow, 4]) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 4]));
                    }
                }
            }
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }
        }

        private void TxtBussine_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtBussine_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BussinessVertical");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBussine_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BussinessVertical");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReportTo_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("ReportTo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void TxtReportTo_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ReportTo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReportTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReportTo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSumm_DoubleClick(object sender, EventArgs e)
        {
            

            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Power");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

       

        private void GrdAttEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Power");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void GrdAttEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Power");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAttEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Power");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("EmpSkill");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void dataGridViewEx2_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save" || StrAction == "Update")
                {
                    Callsearch("Power");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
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

        private void dataGridViewEx2_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Power");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                        FrmV.ShowDialog(this);
                    }
                    else if  (e.KeyCode == Keys.F2)
                    {
                        SW.STRowDelete(GrdProgramCert);
                       

                    }
                    else if (e.KeyCode == Keys.F3)
                  {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdProgramCert.Rows.Insert(GrdProgramCert.CurrentRow.Index, DataGrid);
                  }
                    
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                    SW.SWRowHeaderNo(GrdProgramCert);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dataGridViewEx2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Power");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbSCategory_TextChanged(object sender, EventArgs e)
        {
            if (CmbSCategory.Text == "Contract")
            {
                label37.Visible = true;
                TextVendorCode.Visible = true;
                TextVendorName.Visible = true;

            }
            else
            {
                label37.Visible = false;
                TextVendorCode.Visible = false;
                TextVendorName.Visible = false;
            }
        }

        private void TextVendorCode_DoubleClick(object sender, EventArgs e)
        {
             try
            {
                //if (StrAction == "Save" || StrAction == "Update")
                //{
                    Callsearch("Vendor1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmployeeMaster");
                    FrmV.ShowDialog(this);
              //  }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CheckWeekly_CheckedChanged(object sender, EventArgs e)
        {
            ////if (isLoading) return;

            ////// value change panna try panninaal
            ////if (CheckWeekly.Checked != oldWeeklyValue)
            ////{
            ////    if (!ChkRevision.Checked)
            ////    {
            ////        MessageBox.Show("Revision must for Weekly change");

            ////        // revert back
            ////        CheckWeekly.Checked = oldWeeklyValue;
            ////        return;
            ////    }

            ////    // Revision checked → allow
            ////    oldWeeklyValue = CheckWeekly.Checked;
            ////}
            //if (isFormLoading)
            //    return;

            //// 🔴 Revision checkbox mandatory
            //if (!ChkRevision.Checked)
            //{
            //    MessageBox.Show(
            //        "Revision must for any changes",
            //        "Validation",
            //        MessageBoxButtons.OK,
            //        MessageBoxIcon.Warning
            //    );

            //    // revert checkbox
            //    isFormLoading = true;
            //    CheckWeekly.Checked = oldWeeklyValue;
            //    isFormLoading = false;

            //    return;
            //}

            //// ✅ Revision irundha → accept change
            //oldWeeklyValue = CheckWeekly.Checked;
            if (StrAction != "Save")
            {

            if (isFormLoading)
                return;

            if (!ChkRevision.Checked)
            {
                MessageBox.Show(
                    "Revision must for any changes",
                    "Validation",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );

                isFormLoading = true;
                CheckWeekly.Checked = oldWeeklyValue;
                isFormLoading = false;

                return;
            }

            // Revision ok
            oldWeeklyValue = CheckWeekly.Checked;
            }
        }

        private void CheckWeekly_Click(object sender, EventArgs e)
        {
            //if (isLoading) return;

            //// value change panna try panninaal
            //if (CheckWeekly.Checked != oldWeeklyValue)
            //{
            //    if (!ChkRevision.Checked)
            //    {
            //        MessageBox.Show("Revision must for Weekly change");

            //        // revert back
            //        CheckWeekly.Checked = oldWeeklyValue;
            //        return;
            //    }

            //    // Revision checked → allow
            //    oldWeeklyValue = CheckWeekly.Checked;
            //}
        }

      



        //private void Btndownload_Click(object sender, EventArgs e)
        //{
        //    ////////if (cboType.Text != "")
        //    ////////{
        //        SaveFileDialog sfd = new SaveFileDialog();
        //        sfd.Filter = "Excel (*.xls)|*.xls";
        //        DataTable dtExcel = new DataTable();

        //        if (sfd.ShowDialog() == DialogResult.OK)
        //        {
        //            string filePath = sfd.FileName;

        //            // Initialize Excel Application
        //            Microsoft.Office.Interop.Excel.Application xlApp = new Microsoft.Office.Interop.Excel.Application();
        //            Microsoft.Office.Interop.Excel.Workbook xlWorkbook = xlApp.Workbooks.Add();

        //            // First Sheet
        //            Microsoft.Office.Interop.Excel.Worksheet xlWorksheet1 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets[1];
        //            xlWorksheet1.Name = "Opening Stock Details";

        //            // Headers for first sheet


        //            string[] headers1 = { "EmployeeCategory", "EmployeeType", "EmployeeCode", "EmployeeName", "IncNo", "DepartmentCode", "DesignationCode", "Gender", "DateOfBirth", "MaritalSatus", "DateOfJoin", "DateOfConfirm", "InterviewDate", "PFNo", "ESINo", "CostCenter", "IDCardNo", "SwapCardNo", "BankName", "SalaryACNo", "IDProfType", "IDProfNo", "WorkingStatus", "NormalWorkingHours", "DateOfResign", "SaturdayHoliday", "FirstInLastOut", "DailyTimeSheet", "Present", "LateCount", "FatherOrHusband", "SpouseName", "TempAddress1", "TempAddress2", "TempCity", "TempPincode", "TempState", "TempCountry", "TempPhoneNo", "PermtAddress1", "PermtAddress2", "PermtCity", "PermtPincode", "PermtState", "PermtCountry", "PermtPhoneNo", "ImagePath", "MobileNo1", "Email1", "MobileNo2", "Email2", "PreviousExperiencedYear", "PreviousExperiencedMonth", "CurrentExperiencedYear", "CurrentExperiencedMonth", "ExperiencedYear", "ExperiencedMonth", "UserId", "EntryDate", "ModifiedBy", "ModifiedDate", "OTRate", "OT", "RevFlag", "RevNo", "RevDate", "IFSCNo", "BloodGroup", "PANCardNo", "LocationCode", "SaturdayWorkingday", "ShiftCode", "StartTime", "EndTime", "TotalHrs", "UANNO", "BranchName", "ContractCode", "WorkingLocation", "LunchApplicable", "OTDivisible", "OTType", "RotationalShift", "OutStationEmployee", "PFReq", "ESIReq", "AllDayWorking", "Id", "BusinessVertical", "ReportTo", "EmpSkill", "filepath", "Imagepath1" };
        //            for (int i = 0; i < headers1.Length; i++)
        //            {
        //                xlWorksheet1.Cells[1, i + 1] = headers1[i];
        //                xlWorksheet1.Cells[1, i + 1].Font.Bold = true;
        //            }

        //            // Second Sheet
        //            Microsoft.Office.Interop.Excel.Worksheet xlWorksheet2 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
        //            xlWorksheet2.Name = "Item Master Details";

        //            // Headers for second sheet
        //            string[] headers2 = { "EmployeeCode", "EmployeeName" };
        //            for (int i = 0; i < headers2.Length; i++)
        //            {
        //                xlWorksheet2.Cells[1, i + 1] = headers2[i];
        //                xlWorksheet2.Cells[1, i + 1].Font.Bold = true;
        //            }

        //            // Get data from BL.OpeningStockSelectDt
        //            dtExcel = BL.OpeningStockSelectDt("ItemDetails", "", "", "", "", "");

        //            // Insert data into second sheet
        //            if (dtExcel != null && dtExcel.Rows.Count > 0)
        //            {
        //                for (int row = 0; row < dtExcel.Rows.Count; row++)
        //                {
        //                    xlWorksheet2.Cells[row + 2, 1] = dtExcel.Rows[row]["ItemCode"].ToString(); // Column 1: ItemCode
        //                    xlWorksheet2.Cells[row + 2, 2] = dtExcel.Rows[row]["ItemName"].ToString(); // Column 2: ItemName
        //                }
        //            }

        //            // Save and Open Excel
        //            xlWorkbook.SaveAs(filePath);
        //            xlWorkbook.Close();
        //            xlApp.Quit();

        //            // Open the Excel file automatically
        //            System.Diagnostics.Process.Start(filePath);
        //        }
        //   ////// }
        //    else
        //    {
        //        MessageBox.Show("Please select the Type", SW.strCompanyName);
        //        return;
        //    }
        //}

        //private void LoadData()
        //{
        //    int weeklyCheck = 0;

        //    if (SelectDtData.Rows[i]["Weekly"] != DBNull.Value)
        //    {
        //        weeklyCheck = Convert.ToInt32(SelectDtData.Rows[i]["Weekly"]);
        //    }

        //    // Set checkbox from DB
        //    CheckWeekly.Checked = (weeklyCheck == 1);

        //    // Store original state
        //    originalWeeklyValue = CheckWeekly.Checked;
        //}

       

        }
    }

