using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.SqlClient;
using System.Drawing.Printing;

namespace SWOT_MFG
{
    public partial class FrmLoanOutStandRpt : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();

        public FrmLoanOutStandRpt()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        if(TxtEmployeeCode.Text!="")
                        
                        SW.SWComSearch("SELECT DISTINCT B.WorkingLocation as LocationCode,C.LocationName FROM ViwLoanCalculation A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.EmployeeCode JOIN Tbl_Location C ON B.WorkingLocation = C.LocationCode where a.EmployeeCode='"+TxtEmployeeCode.Text+"'", "Location", "B.WorkingLocation", "c.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        else
                            SW.SWComSearch("SELECT DISTINCT B.WorkingLocation as LocationCode,C.LocationName FROM ViwLoanCalculation A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.EmployeeCode JOIN Tbl_Location C ON B.WorkingLocation = C.LocationCode", "Location", "B.WorkingLocation", "c.LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "LocationLoan":
                        string str = "SELECT DISTINCT B.WorkingLocation as LocationCode,C.LocationName FROM viwLoanDetails A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.EmployeeCode JOIN Tbl_Location C ON B.WorkingLocation = C.LocationCode where 1=1";
                        if (TxtEmployeeCode.Text != "")
                        {
                            str = str + "and" + " " + "A.EmployeeCode=" + "'" + TxtEmployeeCode.Text + "'";
                        }
                        if (TxtLoanReqNo.Text != "")
                        {
                            str = str + "and" + " " + "A.LoanRequestNo=" + "'" + TxtLoanReqNo.Text + "'";
                        }

                        SW.SWComSearch(str, "LocationLoan", "B.WorkingLocation", "C.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                      

                     case "Employee":
                         if (TxtLocationCode.Text != "")
                        
                           //  SW.SWComSearch("SELECT A.EmployeeCode,B.EmployeeName,D.DesignationName,C.DepartmentName FROM ViwLoanCalculation A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.EmployeeCode JOIN Tbl_DepartmentMaster C ON B.DepartmentCode = C.DepartmentCode JOIN Tbl_DesignationMaster D ON B.DesignationCode = D.DesignationCode where B.WorkingLocation='" + TxtLocationCode.Text + "'", "Employee", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "D.DesignationName", "Designation Name", "C.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");

                             SW.SWComSearch("SELECT A.EmployeeCode,B.EmployeeName,D.DesignationName,C.DepartmentName FROM ViwLoanCalculation A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.SwapCardNo JOIN Tbl_DepartmentMaster C ON B.DepartmentCode = C.DepartmentCode JOIN Tbl_DesignationMaster D ON B.DesignationCode = D.DesignationCode where B.WorkingLocation='" + TxtLocationCode.Text + "'", "Employee", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "D.DesignationName", "Designation Name", "C.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");
                        else
                        //    SW.SWComSearch("SELECT A.EmployeeCode,B.EmployeeName,D.DesignationName,C.DepartmentName FROM ViwLoanCalculation A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.EmployeeCode JOIN Tbl_DepartmentMaster C ON B.DepartmentCode = C.DepartmentCode JOIN Tbl_DesignationMaster D ON B.DesignationCode = D.DesignationCode ", "Employee", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "D.DesignationName", "Designation Name", "C.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");
                             SW.SWComSearch("SELECT A.EmployeeCode,B.EmployeeName,D.DesignationName,C.DepartmentName FROM ViwLoanCalculation A JOIN Tbl_EmployeeMaster B ON A.EmployeeCode = B.SwapCardNo JOIN Tbl_DepartmentMaster C ON B.DepartmentCode = C.DepartmentCode JOIN Tbl_DesignationMaster D ON B.DesignationCode = D.DesignationCode ", "Employee", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "D.DesignationName", "Designation Name", "C.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");
                   
                             break;


                    case "EmployeeLoan":
                        string str1 = "select distinct A.EmployeeCode,b.EmployeeName,D.DesignationName,C.DepartmentName from viwLoanDetails A,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d where a.EmployeeCode=b.EmployeeCode and B.DepartmentCode = C.DepartmentCode and B.DesignationCode = D.DesignationCode";
                        if (TxtLocationCode.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "B.WorkingLocation=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtLoanReqNo.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "A.LoanRequestNo=" + "'" + TxtLoanReqNo.Text + "'";
                        }
                       SW.SWComSearch(str1, "EmployeeLoan", "A.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "D.DesignationName", "Designation Name", "C.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "LoanReqNo":
                        string str2 = "select distinct A.LoanRequestNo,A.LoanRequestDate from viwLoanDetails A,Tbl_EmployeeMaster b,Tbl_DepartmentMaster c,Tbl_DesignationMaster d where a.EmployeeCode=b.EmployeeCode and B.DepartmentCode = C.DepartmentCode and B.DesignationCode = D.DesignationCode";
                        if (TxtLocationCode.Text != "")
                        {
                            str2 = str2 + " " + "and" + " " + "B.WorkingLocation=" + "'" + TxtLocationCode.Text + "'";
                        }
                        if (TxtEmployeeCode.Text != "")
                        {
                            str2 = str2 + " " + "and" + " " + "A.EmployeeCode=" + "'" + TxtEmployeeCode.Text + "'";
                        }
                        SW.SWComSearch(str2, "LoanReqNo", "A.LoanRequestNo", "A.LoanRequestDate", this, "where", "Loan RequestNo", "LoanRequest Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "LocationLoan":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Employee":
                        TxtEmployeeCode.Text = FrmView.listvar;
                        TxtEmployeeName.Text = FrmView.ListSubVar;
                        break;
                    case "EmployeeLoan":
                        TxtEmployeeCode.Text = FrmView.listvar;
                        TxtEmployeeName.Text = FrmView.ListSubVar;
                        break;
                    case "LoanReqNo":
                        TxtLoanReqNo.Text = FrmView.listvar;
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (ChkLoandetails.Checked == true)
                {
                    Callsearch("EmployeeLoan");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                    FrmV.Show(this);
                }
                else
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                    FrmV.Show(this);
                }
                


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            lblhelp1.Visible = true;
        }

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    if (ChkLoandetails.Checked == true)
                    {
                        Callsearch("EmployeeLoan");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                 

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {


                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (ChkLoandetails.Checked == true)
                    {
                        Callsearch("EmployeeLoan");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            lblhelp1.Visible = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (ChkLoandetails.Checked == true)
                {
                    Callsearch("LocationLoan");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                    FrmV.Show(this);
                  
                }
                else
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                    FrmV.Show(this);
                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (ChkLoandetails.Checked == true)
                    {
                        Callsearch("LocationLoan");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }


                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (ChkLoandetails.Checked == true)
                    {
                        Callsearch("LocationLoan");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (ChkLoandetails.Checked == false)
                {
                    LoadReport();
                }
                else
                {
                    //if (TxtEmployeeCode.Text != "")
                    //{
                        LoadReportLoandetails();
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Employeecode should not be Empty",SW.strCompanyName);
                    //    return;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadReport()
        {
            try
            {
                GrdLoan.Rows = 1;
                GrdLoan.Cols = 11;
                DataTable Dt = new DataTable();

                Dt = Bl.SelectLoanOutStandRpt(TxtLocationCode.Text, TxtEmployeeCode.Text, "OutStanding","");
                if (Dt.Rows.Count > 0)
                {
                    GrdLoan[0, 0] = "Sl.No";
                    GrdLoan[0, 1] = "Employee Code";
                    GrdLoan[0, 2] = "Employee Name";
                    GrdLoan[0, 3] = "Desgination";
                    GrdLoan[0, 4] = "Department";
                    GrdLoan[0, 5] = "Loan Request No";
                    GrdLoan[0, 6] = "Loan Request Date";
                    GrdLoan[0, 7] = "Loan Amount";
                    GrdLoan[0, 8] = "EMI";
                    GrdLoan[0, 9] = "OutStanding Amount";
                    GrdLoan[0, 10] = "No of Dues";
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdLoan.Rows = GrdLoan.Rows + 1;
                        GrdLoan[GrdLoan.Rows - 1, 1] = Dt.Rows[i]["EmployeeCode"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 2] = Dt.Rows[i]["EmployeeName"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 3] = Dt.Rows[i]["DesignationName"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 4] = Dt.Rows[i]["DepartmentName"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 5] = Dt.Rows[i]["LoanRequestNo"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 6] = Convert.ToDateTime(Dt.Rows[i]["LoanRequestDate"]).ToString("dd/MM/yyyy");
                        GrdLoan[GrdLoan.Rows - 1, 7] = Dt.Rows[i]["LoanAmount"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 8] = Dt.Rows[i]["EMI"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 9] = Dt.Rows[i]["OutStandingAmount"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 10] = Convert.ToDouble(Dt.Rows[i]["NoofDue"].ToString()).ToString("0.00");
                    }
                    SW.SWRowHeaderNoComp(GrdLoan);
                    GrdLoan.AutoSizeCol(8);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReportLoandetails()
        {
            try
            {
                GrdLoan.Rows = 1;
                GrdLoan.Cols = 13;
                DataTable Dt = new DataTable();
                DataTable Dt1 = new DataTable();
                Dt = Bl.SelectLoanOutStandRpt(TxtLocationCode.Text, TxtEmployeeCode.Text, "OutStandingLoandetails", TxtLoanReqNo.Text);
              
                if (Dt.Rows.Count > 0)
                {
                    GrdLoan[0, 0] = "Sl.No";
                    GrdLoan[0, 1] = "Employee Code";
                    GrdLoan[0, 2] = "Employee Name";
                    GrdLoan[0, 3] = "Desgination";
                    GrdLoan[0, 4] = "Department";
                    GrdLoan[0, 5] = "Loan Request No";
                    GrdLoan[0, 6] = "Loan Request Date";
                    GrdLoan[0, 7] = "Loan Amount";
                    GrdLoan[0, 8] = "Outstanding Amount";
                    GrdLoan[0, 9] = "Month";
                    GrdLoan[0, 10] = "Year";
                    GrdLoan[0, 11] = "EMI";
                    GrdLoan[0, 12] = "Paid Amount";
                  
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdLoan.Rows = GrdLoan.Rows + 1;
                        GrdLoan[GrdLoan.Rows - 1, 1] = Dt.Rows[i]["EmployeeCode"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 2] = Dt.Rows[i]["EmployeeName"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 3] = Dt.Rows[i]["DesignationName"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 4] = Dt.Rows[i]["DepartmentName"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 5] = Dt.Rows[i]["LoanRequestNo"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 6] = Convert.ToDateTime(Dt.Rows[i]["LoanRequestDate"]).ToString("dd/MM/yyyy");
                        GrdLoan[GrdLoan.Rows - 1, 7] = Dt.Rows[i]["LoanAmount"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 8] = Dt.Rows[i]["OutstandingAmt"].ToString();
                        GrdLoan[GrdLoan.Rows - 1, 12] = Dt.Rows[i]["CurrentMonthPay"].ToString();
                        if (Dt.Rows[i]["OutstandingAmt"].ToString() == "0.00")
                        {
                            GrdLoan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdLoan.Rows - 1, 0, GrdLoan.Rows - 1, GrdLoan.Cols - 1, Color.Red);
                            GrdLoan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdLoan.Rows - 1, 0, GrdLoan.Rows - 1, GrdLoan.Cols - 1, Color.White);
                        }
                        else
                        {
                            GrdLoan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdLoan.Rows - 1, 0, GrdLoan.Rows - 1, GrdLoan.Cols - 1, Color.Green);
                            GrdLoan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdLoan.Rows - 1, 0, GrdLoan.Rows - 1, GrdLoan.Cols - 1, Color.White);
                        }
              
                        Dt1 = Bl.SelectLoanOutStandRpt(TxtLocationCode.Text, Dt.Rows[i]["EmployeeCode"].ToString(), "GetLoanDetails", Dt.Rows[i]["LoanRequestNo"].ToString());
                        if (Dt1.Rows.Count > 0)
                        {
                            for (int j = 0; j < Dt1.Rows.Count; j++)
                            {
                                GrdLoan.Rows = GrdLoan.Rows + 1;
                                GrdLoan[GrdLoan.Rows - 1, 9] =  Dt1.Rows[j]["PMonth"].ToString();
                                GrdLoan[GrdLoan.Rows - 1, 10] = Dt1.Rows[j]["PYear"].ToString();
                                GrdLoan[GrdLoan.Rows - 1, 11] = Dt1.Rows[j]["EMI"].ToString();
                                GrdLoan[GrdLoan.Rows - 1, 12] = Dt1.Rows[j]["CurrentMonthPay"].ToString();
                            }
                        }

                       
                      
                    }
                 
                    SW.SWRowHeaderNoComp(GrdLoan);
                }
                GrdLoan.AutoSizeCol(8);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            GrdLoan.Rows = 1;
            TxtEmployeeCode.Clear();
            TxtLoanReqNo.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtEmployeeName.Clear();
            ChkLoandetails.Checked = false;

        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdLoan.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdLoan.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdLoan.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            
        }

        private void FrmLoanOutStandRpt_Load(object sender, EventArgs e)
        {

            SW.SWRowHeaderNoComp(GrdLoan);
            GrdLoan.Rows = 1;
           
        }

        private void FrmLoanOutStandRpt_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkLoandetails_CheckedChanged(object sender, EventArgs e)
        {
            TxtEmployeeCode.Clear();
            TxtLoanReqNo.Clear();
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtEmployeeName.Clear();
            if (ChkLoandetails.Checked == true)
            {
                label1.Visible = true;
                TxtLoanReqNo.Visible = true;
            }
            else
            {
                label1.Visible = false;
                TxtLoanReqNo.Visible = false;
                TxtLoanReqNo.Clear();

            }
        }

        private void TxtLoanReqNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (ChkLoandetails.Checked == true)
                {
                    Callsearch("LoanReqNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
          
        }

        private void TxtLoanReqNo_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void TxtLoanReqNo_Leave(object sender, EventArgs e)
        {
            label2.Visible = false;
        }

        private void TxtLoanReqNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (ChkLoandetails.Checked == true)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("LoanReqNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;


                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLoanReqNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (ChkLoandetails.Checked == true)
                    {
                        Callsearch("LoanReqNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "LoanOutStandRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }


                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }




    }
}
