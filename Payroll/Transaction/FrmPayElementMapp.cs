using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    
    public partial class FrmPayElementMapp : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();

        //SqlConnection con;
        //SqlCommand cmd;
        //SqlDataReader TheReader;
       
        private HashSet<string> _usedElementCodes = new HashSet<string>();

        public FrmPayElementMapp()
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

        private void FrmPayElementMapp_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdPayElementMap);
                SW.SWRowHeaderNo(GrdPayElementMap);
                SW.SWGridColor(GrdSPayElementMap);
                SW.SWRowHeaderNo(GrdSPayElementMap);
                CmbEffMon.Visible = false;
                TxtEffYr.Visible = false;
                LblEffDate.Visible = false;
                SW.SetFunctionalrights("HR", "Pay Element Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ShowCurrentMonthYear();
                FillGrid();
                TxtEmployeeCode.Text = EmpClass.Ecode;
                TxtEmployeeName.Text = EmpClass.EName;
                label4.Visible = false;
                TxtEmpcode.Visible = false;
                TxtEmpName.Visible = false;
                BtnProcess.Visible = false;
                if (TxtEmployeeCode.Text == "")
                {
                    FillElement();
                    TxtEmployeeCode.Focus();
                }
                
                else if (TxtEmployeeCode.Text != "")
                {
                    

                    GrdPayElementMap.Rows.Clear();
                    //DataTable Dt = new DataTable();
                    //Dt = BL.SelectEmployeeMaster(TxtEmployeeCode.Text, "", "PayElement");

                    //if (Dt.Rows.Count > 0)
                    //{
                       
                        
                    //        for (int i = 0; i < Dt.Rows.Count; i++)
                    //        {
                    //            GrdPayElementMap.Rows.Add();
                    //            GrdPayElementMap.Rows[i].Cells[0].Value = Dt.Rows[i]["ElementCode"].ToString();
                    //            GrdPayElementMap.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", Dt.Rows[i]["ElementCode"].ToString());
                    //            GrdPayElementMap.Rows[i].Cells[2].Value = Dt.Rows[i]["PercentageOrAmount"].ToString();
                    //            GrdPayElementMap.Rows[i].Cells[3].Value = Dt.Rows[i]["Amount"].ToString();
                    //            GrdPayElementMap.Rows[i].Cells[4].Value = Dt.Rows[i]["MonthOrDaily"].ToString();
                    //            GrdPayElementMap.Rows[i].Cells[5].Value = Dt.Rows[i]["TotalOrWorkedDays"].ToString();
                    //            GrdPayElementMap.Rows[i].Cells[6].Value = Dt.Rows[i]["Applicaple"].ToString();
                    //            String Chk = Dt.Rows[i]["Revised"].ToString();
                    //            if (Chk == "0")
                    //            {
                    //                GrdPayElementMap.Rows[i].Cells[7].Value = false;
                    //            }
                    //            else if (Chk == "1")
                    //            {
                    //                GrdPayElementMap.Rows[i].Cells[7].Value = true;
                    //            }
                    //            GrdPayElementMap.Rows[i].Cells[8].Value = Dt.Rows[i]["PreAmount"].ToString();


                    //            //TxtRevisionNo.Text = SelectDtData.Rows[0]["RevisionNo"].ToString();
                    //            //if (SelectDtData.Rows[0]["RevisionDate"].ToString() == "")
                    //            //{
                    //            //    TxtRevisionDate.Text = "";
                    //            //}
                    //            //else
                    //            //{
                    //            //    TxtRevisionDate.Text = Convert.ToDateTime(SelectDtData.Rows[0]["RevisionDate"].ToString()).ToString("dd/MM/yyyy");
                    //            //}
                    //            //if (TxtRevisionNo.Text == "0")
                    //            //{
                    //            //    TxtRevisionDate.Text = "";
                    //            //}

                                
                    //        }
                    //        ChkRevision.Visible = true;

                    //    }

                    //if (Dt.Rows.Count == 0)
                    //{
                    //    FillElement();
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

        public void FillElement()
        {
            //GrdPayElementMap.Rows.Clear();
            //DataTable SelectDtData = new DataTable();
            ////SelectDtData = BL.SelectPayElementMapping("10052", CmbMonth.Text, TxtYear.Text, "SelectRev", Convert.ToInt16(GrdSPayElementMap.CurrentRow.Cells[4].Value));
            //SelectDtData = BL.SelectPayElementMapping("", "", "", "SelectRev", 0);

            //if (SelectDtData.Rows.Count > 0)
            //{
            //    for (int i = 0; i < SelectDtData.Rows.Count; i++)
            //    {
            //        GrdPayElementMap.Rows.Add();
            //        GrdPayElementMap.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["PayElement"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", SelectDtData.Rows[i]["PayElement"].ToString());
            //        GrdPayElementMap.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["AmountType"].ToString();
            //      //  GrdPayElementMap.Rows[i].Cells[3].Value = "0.00"; SelectDtData.Rows[i]["Amount"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["MonthlyDaily"].ToString();
            //        GrdPayElementMap.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["DaysWorked"].ToString();
            //        //GrdPayElementMap.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["Applicaple"].ToString();
            //        //String Chk = SelectDtData.Rows[i]["Revised"].ToString();
            //        //if (Chk == "0")
            //        //{
            //        //    GrdPayElementMap.Rows[i].Cells[7].Value = false;
            //        //}
            //        //else if (Chk == "1")
            //        //{
            //        //    GrdPayElementMap.Rows[i].Cells[7].Value = true;
            //        //}
            //        //GrdPayElementMap.Rows[i].Cells[8].Value = "0.00";// SelectDtData.Rows[i]["PreAmount"].ToString();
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
            //}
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

        private void FrmPayElementMapp_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmPayElementMapp_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("HR", "Pay Element Mapping");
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
            switch (_strOpt)
            {
                case "Employee":
                  //  SW.SWComSearch("Select EmployeeCode,EmployeeName,SwapCardNo From ViwPayElementMap", "Employee", "EmployeeCode", "Employeename", this, "", "Employee Code", "Employee Name", "Asc", "SwapCardNo", "SwapCard No", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("Select SwapCardNo ,EmployeeName,EmployeeCode From ViwPayElementMap", "Employee", "SwapCardNo ", "Employeename", this, "", "Employee Code", "Employee Name", "Asc", "EmployeeCode", "EmpId", "", "", "", "", "", "", "", "", "", 0, "");
                   
                  break;

                case "SEmployee": if (ChkResign.Checked == true)
                    {
                        if (CmbSMonth.SelectedIndex == -1 && TxtSYear.Text == "")
                        {
                            SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Resign'", "SEmployee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSMonth.SelectedIndex != -1 && TxtSYear.Text == "")
                        {
                            SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Resign' and a.PMonth='" + CmbSMonth.Text + "'", "SEmployee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSMonth.SelectedIndex == -1 && TxtSYear.Text != "")
                        {
                            SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Resign' and a.PYear='" + TxtSYear.Text + "'", "SEmployee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSMonth.SelectedIndex != -1 && TxtSYear.Text != "")
                        {
                            SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Resign' and a.PMonth='" + CmbSMonth.Text + "' and a.PYear='" + TxtSYear.Text + "'", "SEmployee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    else
                    {
                        if (CmbSMonth.SelectedIndex == -1 && TxtSYear.Text == "")
                        {
                            SW.SWComSearch("select distinct b.SwapCardNo,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b,Tbl_EmployeeMasterRev c where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Active' and b.LocationCode=c.LocationCode", "SEmployee", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                           // SW.SWComSearch("select distinct a.EmployeeCode,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Active'", "SEmployee", "a.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSMonth.SelectedIndex != -1 && TxtSYear.Text == "")
                        {
                            SW.SWComSearch("select distinct b.SwapCardNo,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Active' and a.PMonth='" + CmbSMonth.Text + "'", "SEmployee", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSMonth.SelectedIndex == -1 && TxtSYear.Text != "")
                        {
                            SW.SWComSearch("select distinct b.SwapCardNo,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Active' and a.PYear='" + TxtSYear.Text + "'", "SEmployee", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbSMonth.SelectedIndex != -1 && TxtSYear.Text != "")
                        {
                            SW.SWComSearch("select distinct b.SwapCardNo,b.EmployeeName,a.PMonth,a.PYear from Tbl_PayElementMapHt a,Tbl_EmployeeMaster b where a.EmployeeCode=b.EmployeeCode and b.WorkingStatus='Active' and a.PMonth='" + CmbSMonth.Text + "' and a.PYear='" + TxtSYear.Text + "'", "SEmployee", "b.SwapCardNo", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                        }
                    }
                    break;

                //case "Element":
                //    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster", "Element", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "Element":
                    //// Refresh used codes from grid
                    //_usedElementCodes.Clear();
                    //foreach (DataGridViewRow row in GrdPayElementMap.Rows)
                    //{
                    //    if (!row.IsNewRow)
                    //    {
                    //        var code = row.Cells[0].Value as string;
                    //        if (!string.IsNullOrEmpty(code))
                    //            _usedElementCodes.Add(code);
                    //    }
                    //}

                    //// Build SQL to exclude used codes
                    //string sql = "SELECT DISTINCT ElementCode, Description FROM Tbl_PayElementMaster";
                    //if (_usedElementCodes.Count > 0)
                    //{
                    //    var list = string.Join(",", _usedElementCodes.Select(c => "'" + c.Replace("'", "''") + "'"));
                    //    sql += " WHERE ElementCode NOT IN (" + list + ")";
                    //}

                    //SW.SWComSearch(sql, "Element", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                    // ------------------------
                    // Refresh used codes from grid
                    // ------------------------
                    _usedElementCodes.Clear();

                    foreach (DataGridViewRow row in GrdPayElementMap.Rows)
                    {
                        if (!row.IsNewRow)
                        {
                            var code = row.Cells[0].Value as string;
                            if (!string.IsNullOrEmpty(code))
                            {
                                _usedElementCodes.Add(code);
                            }
                        }
                    }

                    string sql = "SELECT DISTINCT ElementCode, Description FROM Tbl_PayElementMaster where 1=1";

                    if (_usedElementCodes.Count > 0)
                    {
                        // Escape single quotes and build list
                        var list = string.Join(",", _usedElementCodes.Select(c => "'" + c.Replace("'", "''") + "'"));
                        sql += " and ElementCode NOT IN (" + list + ")";
                    }

                    SW.SWComSearch(sql, "Element", "ElementCode", "Description", this, "where", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                    break;

                case "ShowEmployee":
                    SW.SWComSearch(" Select distinct c.EmployeeCode,B.EmployeeName From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B,Tbl_PayElementMapHt c Where A.EmployeeCode=B.EmployeeCode and b.EmployeeCode=c.EmployeeCode", "ShowEmployee", "c.EmployeeCode", "B.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

            }
        }


// On row deletion event:
private void GrdPayElementMap_UserDeletedRow(object sender, DataGridViewRowEventArgs e)
{
    var code = e.Row.Cells[0].Value as string;
    if (!string.IsNullOrEmpty(code))
        _usedElementCodes.Remove(code);
}


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Employee":
                    TxtEmployeeCode.Text = FrmView.listvar;
                    TxtEmployeeName.Text = FrmView.ListSubVar;
                    TxtEmpId.Text = FrmView.ListSubVar1;
                    GrdPayElementMap.Focus();
                    break;

                case "ShowEmployee":
                    TxtEmpcode.Text = FrmView.listvar;
                    TxtEmpName.Text = FrmView.ListSubVar;
                    break;

                case "SEmployee":
                    TxtSEmployeeCode.Text = FrmView.listvar;
                    TxtSEmployeeName.Text = FrmView.ListSubVar;
                    GrdSPayElementMap.Focus();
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
               /* case "Element":
                    string selectedCode = FrmView.listvar;
                    string selectedDescr = FrmView.ListSubVar;

                    // Duplicate check
                    if (!SW.SWGridCheckReapted(GrdPayElementMap, selectedCode, 0))
                    {
                        MessageBox.Show("Element Code Already Exist", SW.strCompanyName);
                        return;
                    }

                    int rowCount = GrdPayElementMap.RowCount;

                    int currentRowIndex;
                    if (GrdPayElementMap.CurrentCell != null)
                        currentRowIndex = GrdPayElementMap.CurrentCell.RowIndex;
                    else
                        currentRowIndex = -1;

                    if (currentRowIndex == rowCount - 1 || currentRowIndex < 0)
                    {
                        int newRowIndex = GrdPayElementMap.Rows.Add();
                        DataGridViewRow newRow = GrdPayElementMap.Rows[newRowIndex];
                        newRow.Cells[0].Value = selectedCode;
                        newRow.Cells[1].Value = selectedDescr;
                        newRow.Cells[2].Selected = true;
                        GrdPayElementMap.CurrentCell = newRow.Cells[2];
                    }
                    else
                    {
                        DataGridViewRow curRow = GrdPayElementMap.Rows[currentRowIndex];
                        curRow.Cells[0].Value = selectedCode;
                        curRow.Cells[1].Value = selectedDescr;
                        curRow.Cells[2].Selected = true;
                        GrdPayElementMap.CurrentCell = curRow.Cells[2];
                    }
                    break;
                    */
                    
                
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
                int intMaxRevNo = SW.SWGetMaxValue("Tbl_PayElementMapRev", "RevisionNo", TxtEmpId.Text, "EmployeeCode", "", "");
                if (ChkRevision.Checked == true)
                {
                    StrFlagtype = "Update";
                    InsertTable(StrFlagtype);
                }
                else if (intMaxRevNo == Convert.ToInt32(TxtRevisionNo.Text))
                {
                    StrFlagtype = "Update";
                    InsertTable(StrFlagtype);
                }
                else
                {
                    MessageBox.Show("Update only final revised Mapping", SW.strCompanyName);
                }
            }
        }

        private void InsertTable(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(String)));
            DtData.Columns.Add(new DataColumn("EffMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("EffYear", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PercentageOrAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthOrDaily", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalOrWorkedDays", typeof(String)));
            DtData.Columns.Add(new DataColumn("Applicaple", typeof(String)));
            DtData.Columns.Add(new DataColumn("Revised", typeof(String)));
            DtData.Columns.Add(new DataColumn("PreAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevisionNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RevisionDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            int MonthNo = CmbMonth.SelectedIndex + 1;

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

            int RevisionNo = 0;
            if (TxtRevisionNo.Text == "")
            {
                RevisionNo = 0;
            }
            else
            {
                RevisionNo = Convert.ToInt16(TxtRevisionNo.Text);
            }

            for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EmployeeCode"] = Convert.ToString(TxtEmpId.Text);
                DRow["PMonth"] = Convert.ToString(CmbMonth.Text);
                DRow["PYear"] = Convert.ToString(TxtYear.Text);
                DRow["MonthNo"] = MonthNo;
                DRow["ElementCode"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[0].Value);
                DRow["PercentageOrAmount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[2].Value);
                DRow["Amount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[3].Value);
                DRow["MonthOrDaily"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[4].Value);
                DRow["TotalOrWorkedDays"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[5].Value);
                DRow["Applicaple"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[6].Value);
                bool Approved = Convert.ToBoolean(GrdPayElementMap.Rows[i].Cells[7].Value);
                if (Approved)
                {
                    DRow["Revised"] = 1;
                }
                else
                {
                    DRow["Revised"] = 0;
                }
                if (GrdPayElementMap.Rows[i].Cells[8].Value == null)
                {
                    DRow["PreAmount"] = "0.00";
                }
                else
                {
                    DRow["PreAmount"] = Convert.ToString(GrdPayElementMap.Rows[i].Cells[8].Value);
                }
                DRow["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow["EntryDate"] = EntryDate;
                DRow["RevisionNo"] = RevisionNo;
                DRow["RevisionDate"] = TxtRevisionDate.Text;
                DRow["EffMonth"] = Convert.ToString(CmbEffMon.Text);
                DRow["EffYear"] = Convert.ToString(TxtEffYr.Text);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            int RevisionFlag=0;
            if(ChkRevision.Checked==true)
            {
                RevisionFlag=1;
            }

            int daily = 0;

            if (checkBox1.Checked == true)
            {
                daily = 1;
            }

            dt = BL.PayElementMapping(TxtEmpId.Text, CmbMonth.Text, TxtYear.Text, MonthNo, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, RevisionFlag,CmbEffMon.Text,TxtEffYr.Text,TxtSalary.Text

                , daily, txtTotalAmount.Text);

            DataTable DT1 = BL.SelectCTC(TxtEmpId.Text, CmbMonth.Text, TxtYear.Text, MonthNo);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdPayElementMap.Rows.Clear();
                SW.SetFunctionalrights("HR", "Pay Element Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbMonth.Enabled = true;
                ChkRevision.Visible = false;
                TxtRevisionNo.Visible = false;
                TxtRevisionDate.Visible = false;
                LblRevisionNo.Visible = false;
                CmbEffMon.Visible = false;
                TxtEffYr.Visible = false;
                LblEffDate.Visible = false;
                ShowCurrentMonthYear();
                TxtEmployeeCode.Focus();
                label4.Visible = false;
                TxtEmpcode.Visible = false;
                TxtEmpName.Visible = false;
                BtnProcess.Visible = false;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                //double dblTotal = 0;
                //for (int i = 0; i < GrdPayElementMap.Rows.Count - 1; i++)
                //    {

                //        if ((GrdPayElementMap.Rows[i].Cells[2].Value.ToString() == "Amount"))
                //        {


                //            //if (GrdPayElementMap.CurrentCell.ColumnIndex == 5)
                //            //{
                //                for (int j = 0; j < GrdPayElementMap.Rows.Count - 1; j++)
                //                {

                //                    dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[j].Cells[3].Value);

                //                }
                //           // }
                //        }
                //    }
             


              
                  // txtTotalAmount.Text = dblTotal.ToString(); 
 

                //int daily;

                //for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
                //{
                //    if (Convert.ToString(GrdPayElementMap.Rows[i].Cells[4].Value) == "Daily")
                //    {
                //        // Automatically check the checkbox if the value in the 4th column is "Daily"
                //        checkBox1.Checked = true; // Check the checkbox
                //        daily = 1; // Set daily to 1 when the condition is met
                //    }
                //    else
                //    {

 

                //        checkBox1.Checked = false; // Uncheck the checkbox if the value is not "Daily"
                //    }
                //}



            //    checkBox1.AutoCheck = true;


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
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdPayElementMap))
                        {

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
                                        return;
                                    }
                                    goto Con;
                                }
                            }
                        Con:
                            if (ChkRevision.Checked == false)
                            {
                                String EmpCode = SW.SWGet_NameTwo("EmployeeCode", "Tbl_SalaryProcess", "EmployeeCode", TxtEmpId.Text, "PMonth", CmbMonth.Text);

                                if (TxtEmpId.Text == EmpCode)
                                {
                                    MessageBox.Show("This EmployeeCode Is Process This Month", SW.strCompanyName);
                                }
                                else
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {

                                        ChangeRecord(StrAction);
                                        FillElement();

                                    }
                                }

                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {

                                    ChangeRecord(StrAction);
                                    FillElement();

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
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("HR", "Pay Element Mapping");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdPayElementMap.Rows.Clear();
                    StrAction = "Save";
                    CmbMonth.Enabled = true;
                    ChkRevision.Visible = false;
                    TxtRevisionNo.Visible = false;
                    TxtRevisionDate.Visible = false;
                    LblRevisionNo.Visible = false;
                    CmbEffMon.Visible = false;
                    TxtEffYr.Visible = false;
                    LblEffDate.Visible = false;
                    ShowCurrentMonthYear();
                    TxtEmployeeCode.Focus();
                    FillElement();
                    label4.Visible = false;
                    TxtEmpcode.Visible = false;
                    TxtEmpName.Visible = false;
                    BtnProcess.Visible = false;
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

        private void TxtEmployeeCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TxtEmployeeCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    LblHelp1.Visible = true;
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

        private void TxtEmployeeCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TxtEmployeeCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TxtEmployeeCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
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
                        int MonthNo = CmbMonth.SelectedIndex + 1;
                        if (SW.ChkRepeatData("Tbl_PayElementMapHt", "EmployeeCode", TxtEmpId.Text) == false)
                        {
                            TxtEmployeeCode.Clear();
                            TxtEmployeeName.Clear();
                            TxtEmployeeCode.Focus();
                            MessageBox.Show("Employee Code Already Exists in this Month", CompanyName);
                            return;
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

        private void TxtYear_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtYear.Text != "")
            //    {
            //        if (TxtYear.Text.Length == 4)
            //        {
            //            if (StrAction == "Save")
            //            {
            //                int MonthNo = CmbMonth.SelectedIndex + 1;
            //                if (SW.ChkRepeatDataThree("Tbl_PayElementMapHt", "EmployeeCode", TxtEmployeeCode.Text, "MonthNo", MonthNo.ToString(), "PYear", TxtYear.Text) == false)
            //                {
            //                    TxtYear.Clear();
            //                    MessageBox.Show("Employee Code Already Exists in this Month", CompanyName);
            //                    return;
            //                }
            //            }
            //        }
            //        else
            //        {
            //            MessageBox.Show("Enter valid Year", CompanyName);
            //            TxtYear.Clear();
            //            TxtYear.Focus();
            //        }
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

        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
        //    try
        //    {
        //        if (CmbMonth.Text != "")
        //        {
        //            if (StrAction == "Save")
        //            {
        //                int MonthNo = CmbMonth.SelectedIndex + 1;
        //                if (SW.ChkRepeatDataThree("Tbl_PayElementMapHt", "EmployeeCode", TxtEmployeeCode.Text, "MonthNo", MonthNo.ToString(), "PYear", TxtYear.Text) == false)
        //                {
        //                    CmbMonth.SelectedIndex = -1;
        //                    MessageBox.Show("Employee Code Already Exists in this Month", CompanyName);
        //                    return;
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void TxtEmployeeName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdPayElementMap_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Element");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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
                //for (int i = 0; i < GrdPayElementMap.Rows.Count - 1; i++)
                //{
                //    ////    //if ((GrdPayElementMap.Rows[i].Cells[2].Value.ToString()=="Amount") && (GrdPayElementMap.Rows[i].Cells[0].Value.ToString()!="Salary"))
                    ////    //{
                    ////    if ((i>0) &&(i<6))
                    ////    {
                    ////        dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[i].Cells[3].Value);
                    ////    }

                    ////}
              //if (GrdPayElementMap.CurrentCell.ColumnIndex == 3)
              //  {
              //      for (int i = 0; i < GrdPayElementMap.Rows.Count - 1; i++)
              //      {

              //          if ((GrdPayElementMap.Rows[i].Cells[2].Value.ToString() == "Amount"))
              //          {


                         /*   if (GrdPayElementMap.CurrentCell.ColumnIndex == 3)
                            {
                                for (int j = 0; j < GrdPayElementMap.Rows.Count - 1; j++)
                                {

                                    dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[j].Cells[3].Value);

                                }
                            } */
                //        }
                //    }
                //}


              //txtTotalAmount.Text = dblTotal.ToString(); 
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

            //double dblTotal = 0;
            //if (GrdPayElementMap.CurrentCell.ColumnIndex == 3)
            //{
            //    for (int j = 0; j < GrdPayElementMap.Rows.Count - 1; j++)
            //    {

            //        dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[j].Cells[3].Value);

            //    }
            //}
            //txtTotalAmount.Text = dblTotal.ToString();
        }

        private void GrdPayElementMap_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPayElementMap.CurrentCell.ColumnIndex == 3)
                {
                    double dblTotal = 0;
                    String PERCENTAGE = Convert.ToString(GrdPayElementMap.CurrentRow.Cells[2].Value);
                    String AMOUNT = Convert.ToString(GrdPayElementMap.CurrentRow.Cells[2].Value);
                    Double Per = Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[3].Value);
                    for (int i = 0; i < GrdPayElementMap.RowCount - 1; i++)
                    {
                        //double dblTotal = 0;
                        //String PERCENTAGE = Convert.ToString(GrdPayElementMap.CurrentRow.Cells[2].Value);
                        //String AMOUNT = Convert.ToString(GrdPayElementMap.CurrentRow.Cells[2].Value);
                        //Double Per = Convert.ToDouble(GrdPayElementMap.CurrentRow.Cells[3].Value);
                        if (PERCENTAGE == "Percentage" && Per > 100.00)
                        {
                            MessageBox.Show("Percentage should be less than 100", CompanyName);
                            GrdPayElementMap.CurrentRow.Cells[3].Value = 0.00;
                        }
                        else
                        {
                            dblTotal = dblTotal + Convert.ToDouble(GrdPayElementMap.Rows[i].Cells[3].Value);
                        }
                       

                    }
                    if (PERCENTAGE != "Percentage")
                    {
                        txtTotalAmount.Text = dblTotal.ToString();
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
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPayElementMap, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdPayElementMap.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Element");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdPayElementMap);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPayElementMap.Rows.Insert(GrdPayElementMap.CurrentRow.Index, DataGrid);
                }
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

        private void GrdPayElementMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdPayElementMap.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Element");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TbCtrlPayElementMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlPayElementMap.SelectedTab.Text == "Edit")
                {
                     FillGrid();
                     SW.SWCntrlsClear(this);
                     ChkRevision.Checked = false;
                    //CmbMonth.SelectedIndex = -1;
                    //CmbSMonth.SelectedIndex = -1;
                    GrdPayElementMap.Rows.Clear();
                    FillElement();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        ChkRevision.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        LblRevisionNo.Visible = false;
                        CmbEffMon.Visible = false;
                        TxtEffYr.Visible = false;
                        LblEffDate.Visible = false;
                        CmbMonth.Enabled = true;
                        ShowCurrentMonthYear();
                        FillElement();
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

        private void TxtYear_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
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

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    SW.NumbersOnly(TxtYear.Text, e);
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

        private void TxtSEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEmployee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TxtSEmployeeName_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSHelp.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SEmployee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TxtSEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SEmployee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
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

        private void TxtSEmployeeName_Leave(object sender, EventArgs e)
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
            //try
            //{
            //    if (TxtSEmployeeCode.Text != "")
            //    {
             
            //        if (TxtSYear.Text == "" && CmbSMonth.Text == "")
            //        {
            //            dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, "", "", "TxtChngdWithEmp", 0);
            //            //StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' group by  A.EmployeeCode,B.EmployeeName";
            //        }
            //        else if (TxtSYear.Text != "" && CmbSMonth.Text == "")
            //        {
            //            dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, TxtSYear.Text, "", "TxtChngdWitempyear", 0);
            //            // StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PYear='" + TxtSYear.Text + "' group by  A.EmployeeCode,B.EmployeeName";
            //        }
            //        else if (TxtSYear.Text == "" && CmbSMonth.Text != "")
            //        {
            //            dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, "", CmbSMonth.Text, "TxtChngdWitempmon", 0);
            //            // StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PMonth='" + CmbSMonth.Text + "' group by  A.EmployeeCode,B.EmployeeName";
            //        }
            //        else
            //        {
            //            dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, TxtSYear.Text, CmbSMonth.Text, "TxtChngdWitempmonyr", 0);
            //            //StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PMonth='" + CmbSMonth.Text + "' and A.PYear='" + TxtSYear.Text + "' group by  A.EmployeeCode,B.EmployeeName";
            //        }
           
            //        GrdSPayElementMap.Rows.Clear();
            //        if (dt.Rows.Count>0)
            //        {
            //            for(int i=0;i<dt.Rows.Count;i++)
            //            {
            //                GrdSPayElementMap.Rows.Add();
            //                GrdSPayElementMap.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
            //                GrdSPayElementMap.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
            //                GrdSPayElementMap.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
            //            }
            //        }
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

        private void CmbSMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (CmbSMonth.Text != "")
            //    {
            //        con = SW.SwotConnection();
            //        con.Open();
            //        String StrSql = "";
            //        if (TxtSEmployeeCode.Text == "" && TxtSYear.Text == "")
            //        {
            //            StrSql = "Select A.EmployeeCode,B.EmployeeName From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PMonth='" + CmbSMonth.Text + "'";
            //        }
            //        else if (TxtSEmployeeCode.Text != "" && TxtSYear.Text == "")
            //        {
            //            StrSql = "Select A.EmployeeCode,B.EmployeeName From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PMonth='" + CmbSMonth.Text + "' and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
            //        }
            //        else if (TxtSEmployeeCode.Text == "" && TxtSYear.Text != "")
            //        {
            //            StrSql = "Select A.EmployeeCode,B.EmployeeName From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PMonth='" + CmbSMonth.Text + "' and A.PYear='" + TxtSYear.Text + "'";
            //        }
            //        else
            //        {
            //            StrSql = "Select A.EmployeeCode,B.EmployeeName From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PMonth='" + CmbSMonth.Text + "' and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PYear='" + TxtSYear.Text + "'";
            //        }
            //        cmd = new SqlCommand(StrSql, con);
            //        TheReader = cmd.ExecuteReader();
            //        int row = 0;
            //        GrdSPayElementMap.Rows.Clear();
            //        if (TheReader.HasRows)
            //        {
            //            while (TheReader.Read())
            //            {
            //                GrdSPayElementMap.Rows.Add();
            //                GrdSPayElementMap.Rows[row].Cells[0].Value = TheReader["EmployeeCode"].ToString();
            //                GrdSPayElementMap.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
            //                row += 1;
            //            }
            //        }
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

        private void TxtSYear_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSYear.Text != "")
            //    {
            //        if (TxtSYear.Text.Length == 4)
            //        {
            //            con = SW.SwotConnection();
            //            con.Open();
            //            String StrSql = "";
            //            if (TxtSEmployeeCode.Text == "" && CmbSMonth.Text == "")
            //            {
            //                StrSql = "Select A.EmployeeCode,B.EmployeeName,A.PMonth,A.PYear From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PYear='" + TxtSYear.Text + "'";
            //            }
            //            else if (TxtSEmployeeCode.Text != "" && CmbSMonth.Text == "")
            //            {
            //                StrSql = "Select A.EmployeeCode,B.EmployeeName,A.PMonth,A.PYear From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PYear='" + TxtSYear.Text + "' and A.EmployeeCode='" + TxtSEmployeeCode.Text + "'";
            //            }
            //            else if (TxtSEmployeeCode.Text == "" && CmbSMonth.Text != "")
            //            {
            //                StrSql = "Select A.EmployeeCode,B.EmployeeName,A.PMonth,A.PYear From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PYear='" + TxtSYear.Text + "' and A.PMonth='" + CmbSMonth.Text + "'";
            //            }
            //            else
            //            {
            //                StrSql = "Select A.EmployeeCode,B.EmployeeName,A.PMonth,A.PYear From Tbl_PayElementMapHt A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and PYear='" + TxtSYear.Text + "' and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PMonth='" + CmbSMonth.Text + "'";
            //            }
            //            cmd = new SqlCommand(StrSql, con);
            //            TheReader = cmd.ExecuteReader();
            //            int row = 0;
            //            GrdSPayElementMap.Rows.Clear();
            //            if (TheReader.HasRows)
            //            {
            //                while (TheReader.Read())
            //                {
            //                    GrdSPayElementMap.Rows.Add();
            //                    GrdSPayElementMap.Rows[row].Cells[0].Value = TheReader["EmployeeCode"].ToString();
            //                    GrdSPayElementMap.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
            //                    GrdSPayElementMap.Rows[row].Cells[2].Value = TheReader["PMonth"].ToString();
            //                    GrdSPayElementMap.Rows[row].Cells[3].Value = TheReader["PYear"].ToString();
            //                    row += 1;
            //                }
            //            }
            //        }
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

        private void TxtSYear_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSYear.Text != "")
                {
                    if (TxtSYear.Text.Length != 4)
                    {
                        MessageBox.Show("Enter Valid Year", CompanyName);
                        TxtSYear.Clear();
                        TxtSYear.Focus();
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

        private void FillGrid()
        {
            //GrdSPayElementMap.Rows.Clear();
            DataTable dt = new DataTable();
            if (ChkResign.Checked == true)
            {
                dt = BL.SelectPayElementMapping("", "", "", "Fill", 0);
                //cmd = new SqlCommand("Select distinct A.EmployeeCode,B.EmployeeName,max(RevisionNo) as RevisionNo  From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and   B.WorkingStatus='Resign' group by  A.EmployeeCode,B.EmployeeName", con);
            }
            else
            {
                dt = BL.SelectPayElementMapping("", "", "", "FillWithChk", 0);
            //   cmd =new SqlCommand("Select distinct A.EmployeeCode,B.EmployeeName,max(RevisionNo) as RevisionNo  From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and   B.WorkingStatus='Active' group by  A.EmployeeCode,B.EmployeeName", con);
            }
            if (dt.Rows.Count>0)
            {
               //for(int i=0;i<dt.Rows.Count;i++)
               // {
               //     GrdSPayElementMap.Rows.Add();
               //     GrdSPayElementMap.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
               //     GrdSPayElementMap.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
               //     GrdSPayElementMap.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
               // }
                GrdSPayElementMap.AutoGenerateColumns = false;
                GrdSPayElementMap.DataSource = dt;
            }
        }

        private void FillGrid1()
        {
          
            DataTable dt = new DataTable();
            if (ChkResign.Checked == true)
            {
                dt = BL.SelectPayElementMapping("", "", "", "Fill1", 0);
               
            }
            else
            {
                dt = BL.SelectPayElementMapping("", "", "", "FillWithChk", 0);
              
            }
            if (dt.Rows.Count > 0)
            {
              
                GrdSPayElementMap.AutoGenerateColumns = false;
                GrdSPayElementMap.DataSource = dt;
            }
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEmployeeCode.Clear();
                TxtSEmployeeName.Clear();
                CmbSMonth.SelectedIndex = -1;
                TxtSYear.Clear();
                GrdSPayElementMap.AutoGenerateColumns = false;
                GrdSPayElementMap.DataSource = dt;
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

        private void GrdSPayElementMap_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSPayElementMap.CurrentCell.ColumnIndex == 5)
                    {
                        FrmPayElementMapp_Activated("", e);
                        SW.SetFunctionalrights("HR", "Pay Element Mapping");
                        StrAction = "Update";
                      //  TxtEmployeeCode.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value);
                        //TxtEmpId.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value);
                        TxtEmpId.Text = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "SwapCardNo", Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value));
                        TxtEmployeeCode.Text = SW.SWGet_Name("SwapCardNo", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpId.Text);
                        TxtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtEmpId.Text);
                        CmbMonth.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[2].Value);
                        TxtYear.Text = Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[3].Value);

                        checkBox1.Text = SW.SWGet_Name("daily", "Tbl_PayElementMapHt", "EmployeeCode", TxtEmpId.Text);

                       // checkBox1.Enabled = false;
                        if (checkBox1.Text == "1")
                        {
                            checkBox1.Checked = true;
                        }
                        else
                        {
                            checkBox1.Checked = false;
                        }

                        dt = BL.SelectPayElementMapping(TxtEmpId.Text, "", "", "SelectHeader", Convert.ToInt32(GrdSPayElementMap.CurrentRow.Cells[4].Value));
                        if (dt.Rows.Count > 0)
                        {
                            TxtRevisionNo.Text = dt.Rows[0]["RevisionNo"].ToString();

                            if ((dt.Rows[0]["RevisionDate"]).ToString() == "")
                            {
                                TxtRevisionDate.Text = "";
                            }
                            else
                            {
                                TxtRevisionDate.Text = Convert.ToDateTime(dt.Rows[0]["RevisionDate"]).ToString();
                            }
                            TxtEffYr.Text = dt.Rows[0]["EffYear"].ToString();
                            CmbEffMon.Text = dt.Rows[0]["EffMonth"].ToString();
                            TxtSalary.Text = dt.Rows[0]["Salary"].ToString();
                            txtTotalAmount.Text = dt.Rows[0]["TotalAmount"].ToString();
                          
                            
                        }
                       /// DisplayDtTable(TxtEmployeeCode.Text, CmbMonth.Text, TxtYear.Text, "SelectRev", Convert.ToInt16(GrdSPayElementMap.CurrentRow.Cells[4].Value));
                        DisplayDtTable(TxtEmpId.Text, CmbMonth.Text, TxtYear.Text, "SelectDt", Convert.ToInt16(GrdSPayElementMap.CurrentRow.Cells[4].Value));
                      

                        TbCtrlPayElementMap.SelectedTab = Add;
                        GrdPayElementMap.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                        CmbMonth.Enabled = false;
                    }
                    else if (GrdSPayElementMap.CurrentCell.ColumnIndex == 6)
                    {
                        FrmPayElementMapp_Activated("", e);
                        SW.SetFunctionalrights("HR", "Pay Element Mapping");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        if (SW.ChkReverseData("This Revision No", "Tbl_SalaryProcess", "RevNo", Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[4].Value), "Employeecode", Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value), "Salary Process"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectPayElementMapping(Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[0].Value), Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[1].Value), Convert.ToString(GrdSPayElementMap.CurrentRow.Cells[2].Value), "Delete", Convert.ToInt16(GrdSPayElementMap.CurrentRow.Cells[3].Value));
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSPayElementMap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSPayElementMap_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSPayElementMap);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String ElementCode, String Month, String Year, String Type, int RevisionNo)
        {
            GrdPayElementMap.Rows.Clear();
            DataTable SelectDtData = new DataTable();
            SelectDtData = BL.SelectPayElementMapping(ElementCode, Month, Year, Type, RevisionNo);
            if (SelectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < SelectDtData.Rows.Count; i++)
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


                    //TxtRevisionNo.Text = SelectDtData.Rows[0]["RevisionNo"].ToString();
                    //if (SelectDtData.Rows[0]["RevisionDate"].ToString() == "")
                    //{
                    //    TxtRevisionDate.Text = "";
                    //}
                    //else
                    //{
                    //    TxtRevisionDate.Text = Convert.ToDateTime(SelectDtData.Rows[0]["RevisionDate"].ToString()).ToString("dd/MM/yyyy");
                    //}
                    //if (TxtRevisionNo.Text == "0")
                    //{
                    //    TxtRevisionDate.Text = "";
                    //}


                }
                ChkRevision.Visible = true;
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
                        TxtRevisionNo.Visible = true;
                        TxtRevisionDate.Visible = true;
                        CmbEffMon.Visible = true;
                        TxtEffYr.Visible = true;
                        LblEffDate.Visible = true;

                        int count = 0;
                        dt = BL.SelectPayElementMapping(TxtEmpId.Text, "", "", "ChkRev", 0);
                        if (dt.Rows[0]["RevisionNo"] == DBNull.Value)
                        {
                            count = 1;
                        }
                        else
                        {
                            count = Convert.ToInt32(dt.Rows[0]["RevisionNo"].ToString());
                            count += 1;
                        }
                        TxtRevisionNo.Text = count.ToString();
                        TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        LblRevisionNo.Visible = false;
                        TxtRevisionNo.Visible = false;
                        TxtRevisionDate.Visible = false;
                        CmbEffMon.Visible = false;
                        TxtEffYr.Visible = false;
                        LblEffDate.Visible = false;
                        TxtRevisionNo.Clear();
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

        private void FrmPayElementMapp_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Pay Element Mapping", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Pay Element Mapping", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }

                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "0";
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
                TxtSEmployeeCode.Clear();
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

        private void TxtSalary_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(TxtSalary, e);
        }

        private void TxtSalary_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(TxtSalary);
        }

        private void ChkRepeat_CheckedChanged(object sender, EventArgs e)
        {
            TxtEmpcode.Clear();
            TxtEmpName.Clear();
            GrdPayElementMap.Rows.Clear();

            if (ChkRepeat.Checked == true)
            {
                label4.Visible = true;
                TxtEmpcode.Visible = true;
                TxtEmpName.Visible = true;
                BtnProcess.Visible = true;
            }
            else
            {
                label4.Visible = false;
                TxtEmpcode.Visible = false;
                TxtEmpName.Visible = false;
                BtnProcess.Visible = false;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtEmpcode.Text != "")
                {
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectPayElementMapping(TxtEmpcode.Text, "", "", "FillEmployee", 0);
                    if (Dt.Rows.Count > 0)
                    {
                        GrdPayElementMap.Rows.Clear();
                        for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            GrdPayElementMap.Rows.Add();
                            GrdPayElementMap.Rows[i].Cells[0].Value = Dt.Rows[i]["ElementCode"].ToString();
                            GrdPayElementMap.Rows[i].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", Dt.Rows[i]["ElementCode"].ToString());
                            GrdPayElementMap.Rows[i].Cells[2].Value = Dt.Rows[i]["PercentageOrAmount"].ToString();
                            GrdPayElementMap.Rows[i].Cells[3].Value = Dt.Rows[i]["Amount"].ToString();
                            GrdPayElementMap.Rows[i].Cells[4].Value = Dt.Rows[i]["MonthOrDaily"].ToString();
                            GrdPayElementMap.Rows[i].Cells[5].Value = Dt.Rows[i]["TotalOrWorkedDays"].ToString();
                            GrdPayElementMap.Rows[i].Cells[6].Value = Dt.Rows[i]["Applicaple"].ToString();
                            String Chk = Dt.Rows[i]["Revised"].ToString();
                            if (Chk == "0")
                            {
                                GrdPayElementMap.Rows[i].Cells[7].Value = false;
                            }
                            else if (Chk == "1")
                            {
                                GrdPayElementMap.Rows[i].Cells[7].Value = true;
                            }
                            GrdPayElementMap.Rows[i].Cells[8].Value = Dt.Rows[i]["PreAmount"].ToString();

                        }

                    }
                }
                else
                {
                    MessageBox.Show("Employee Code should not be empty");
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
          }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtEmpcode_DragDrop(object sender, DragEventArgs e)
        {

        }

        private void TxtEmpcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ShowEmployee");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ShowEmployee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEmpcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ShowEmployee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PayElementMap");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployeeName_TextChanged(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();

            dt = BL.SelectPayElementMapping("TxtSEmployeeName.Text", "", "", "TextChanged", 0);
            
           
            if (dt.Rows.Count > 0)
            {

                GrdSPayElementMap.AutoGenerateColumns = false;
                GrdSPayElementMap.DataSource = dt;
            }
            //DataTable dt = new DataTable();
            //GrdSPayElementMap.AutoGenerateColumns = false;
            //GrdSPayElementMap.DataSource = dt;
        }

        private void BTNget_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEmployeeCode.Text != "")
                {

                    if (TxtSYear.Text == "" && CmbSMonth.Text == "")
                    {
                        dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, "", "", "TxtChngdWithEmp", 0);
                        //StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' group by  A.EmployeeCode,B.EmployeeName";
                    }
                    else if (TxtSYear.Text != "" && CmbSMonth.Text == "")
                    {
                        dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, TxtSYear.Text, "", "TxtChngdWitempyear", 0);
                        // StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PYear='" + TxtSYear.Text + "' group by  A.EmployeeCode,B.EmployeeName";
                    }
                    else if (TxtSYear.Text == "" && CmbSMonth.Text != "")
                    {
                        dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, "", CmbSMonth.Text, "TxtChngdWitempmon", 0);
                        // StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PMonth='" + CmbSMonth.Text + "' group by  A.EmployeeCode,B.EmployeeName";
                    }
                    else
                    {
                        dt = BL.SelectPayElementMapping(TxtSEmployeeCode.Text, TxtSYear.Text, CmbSMonth.Text, "TxtChngdWitempmonyr", 0);
                        //StrSql = "Select distinct A.EmployeeCode,B.EmployeeName,max(a.RevisionNo) as  RevisionNo From Tbl_PayElementMapRev A,Tbl_EmployeeMaster B Where A.EmployeeCode=B.EmployeeCode and A.EmployeeCode='" + TxtSEmployeeCode.Text + "' and A.PMonth='" + CmbSMonth.Text + "' and A.PYear='" + TxtSYear.Text + "' group by  A.EmployeeCode,B.EmployeeName";
                    }

                   // GrdSPayElementMap.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {
                        //for (int i = 0; i < dt.Rows.Count; i++)
                        //{
                        //    GrdSPayElementMap.Rows.Add();
                        //    GrdSPayElementMap.Rows[i].Cells[0].Value = dt.Rows[i]["EmployeeCode"].ToString();
                        //    GrdSPayElementMap.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeName"].ToString();
                        //    GrdSPayElementMap.Rows[i].Cells[4].Value = dt.Rows[i]["RevisionNo"].ToString();
                        //}
                        GrdSPayElementMap.AutoGenerateColumns = false;
                        GrdSPayElementMap.DataSource = dt;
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

      
    }

   
}
