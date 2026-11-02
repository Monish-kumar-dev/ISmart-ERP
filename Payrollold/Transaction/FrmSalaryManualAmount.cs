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
    public partial class FrmSalaryManualAmount : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        public FrmSalaryManualAmount()
        {
            InitializeComponent();
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
              
                case "EmployeeMaster":

                    SW.SWComSearch("  select distinct a.EmployeeCode,a.EmployeeName,a.DesignationCode,a.SwapCardNo from Tbl_EmployeeMaster a  where a.WorkingStatus='Active' and a.LocationCode ='" + TxtSLocationCode.Text + "' and a.EmployeeType='"+CmbEmpType.Text+"'", "EmployeeMaster", "a.EmployeeCode", "a.EmployeeName", this, "where", "Employee Code", "Employee Name", "Asc", "a.DesignationCode", "Designation Code", "a.SwapCardNo", "Swap Card No", "", "", "", "", "", "", "", 0, "");

                    break;

                case "Location":
                    SW.SWComSearch("select distinct a.LocationCode,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where a.LocationCode=b.LocationCode", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "Element":
                    SW.SWComSearch("select a.ElementCode,b.Description from SalaryProcessOrder a,Tbl_PayElementMaster b where a.ElementCode=b.ElementCode and a.Editable=1", "Element", "a.ElementCode", "b.Description", this, "where", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtSLocationCode.Text = FrmView.listvar;
                    TxtSLocationName.Text = FrmView.ListSubVar;
                    break;

                case "EmployeeMaster":
                    int RowCount = FlxGrdSalaryProcess.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlxGrdSalaryProcess, FrmView.listvar, 1))
                    {
                        FlxGrdSalaryProcess[RowCount, 1] = FrmView.listvar;
                        FlxGrdSalaryProcess[RowCount, 2] = FrmView.ListSubVar;
                        DataTable dt1 = new DataTable();
                        dt1 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "Element");
                        for (int j = 0; j < dt1.Rows.Count; j++)
                        {
                            FlxGrdSalaryProcess[RowCount, j + 3] = "0.00"; 
                        }
                    }
                    else
                    {
                        MessageBox.Show("Employee Already Exists", SW.strCompanyName);
                    }
                  
                    break;


                case "Element":
                     RowCount = GrdAmountEntry.RowCount;
                     if ((GrdAmountEntry.CurrentCell.RowIndex + 1) == RowCount)
                     {

                         RowCount = GrdAmountEntry.RowCount;
                         GrdAmountEntry.Rows.Add();
                         GrdAmountEntry.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                         GrdAmountEntry.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;

                     }
                     else
                     {

                         GrdAmountEntry.CurrentRow.Cells[2].Value = FrmView.listvar;
                         GrdAmountEntry.CurrentRow.Cells[3].Value = FrmView.ListSubVar;

                       
                     }
                    break;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtSLocationName.Text != "")
            {
                if (CmbEmpType.Text != "")
                {
                    DataTable dt2 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "CheckRepeat");
                    if (dt2.Rows.Count > 0)
                    {
                        if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                        {
                            MessageBox.Show("Already Processed", SW.strCompanyName);
                            return;
                        }
                    }
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "Element");
                    if (dt1.Rows.Count > 0)
                    {
                        FlxGrdSalaryProcess.Cols.Count = 3;
                        for (int i = 0; i < dt1.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Cols.Add();
                            FlxGrdSalaryProcess[0, 3 + i] = dt1.Rows[i]["Description"].ToString();
                        }
                    }
                    DataTable dt = new DataTable();
                    dt = BL.SelectSalaryManualAmount(TxtSLocationCode.Text,CmbEmpType.Text, CmbMonth.Text,TxtYear.Text, "EmpMaster");
                    GrdAmountEntry.Rows.Clear();
                    if (dt.Rows.Count > 0)
                    {                        
                        FlxGrdSalaryProcess.Rows.Count = 1;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Rows.Add();
                            FlxGrdSalaryProcess[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                            FlxGrdSalaryProcess[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                FlxGrdSalaryProcess[i + 1, j + 3] = "0.00";
                            }
                        }
                        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                    }
                    
                    FlxGrdSalaryProcess.AutoSizeCols();
                }
                else
                {
                    MessageBox.Show("Select Employee Type", SW.strCompanyName);
                }
            }
            else
            {
                MessageBox.Show("Select Location Name", SW.strCompanyName);
            }

        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
            FrmV.ShowDialog(this);
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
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

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void GrdAmountEntry_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdAmountEntry.CurrentCell.ColumnIndex == 0)
            {
                if (TxtSLocationName.Text != "")
                {
                    if (CmbEmpType.Text != "")
                    {
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Employee Type", SW.strCompanyName);
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Name", SW.strCompanyName);
                }
            }
            if (GrdAmountEntry.CurrentCell.ColumnIndex == 2)
            {
                if (TxtSLocationName.Text != "")
                {
                    if (CmbEmpType.Text != "")
                    {
                        Callsearch("Element");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Employee Type", SW.strCompanyName);
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Name", SW.strCompanyName);
                }
            }
        }

        private void GrdAmountEntry_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdAmountEntry, 0, 13);
            }
            if (e.KeyCode == Keys.F1)
            {
                if (GrdAmountEntry.CurrentCell.ColumnIndex == 0)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (CmbEmpType.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Employee Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Location Name", SW.strCompanyName);
                    }
                }
                if (GrdAmountEntry.CurrentCell.ColumnIndex == 2)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (CmbEmpType.Text != "")
                        {
                            Callsearch("Element");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Employee Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Location Name", SW.strCompanyName);
                    }
                }
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdAmountEntry);
            }
            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdAmountEntry.Rows.Insert(GrdAmountEntry.CurrentRow.Index, DataGrid);
            }
            SW.SWRowHeaderNo(GrdAmountEntry);
        }

        private void GrdAmountEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (GrdAmountEntry.CurrentCell.ColumnIndex == 0)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (CmbEmpType.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Employee Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Location Name", SW.strCompanyName);
                    }
                }
                if (GrdAmountEntry.CurrentCell.ColumnIndex == 2)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (CmbEmpType.Text != "")
                        {
                            Callsearch("Element");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Employee Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Location Name", SW.strCompanyName);
                    }
                }
            }
        }

        private void FrmSalaryManualAmount_Load(object sender, EventArgs e)
        {
            ShowCurrentMonthYear();
            SW.SetFunctionalrights("HR", "Salary Manual Entry");
            StrAction = "Save";
            BtnSubmit.Text = "&Submit";
            SW.SWFormButtonStatus(this, "Save");
                String StrGradeName = "";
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
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            DataTable dt2 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "CheckRepeat");
                            if (dt2.Rows.Count > 0)
                            {
                                if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                                {
                                    MessageBox.Show("Already Processed", SW.strCompanyName);
                                    return;
                                }
                            }
                        }
                    }

                    if (FlxGrdSalaryProcess.Cols.Count == 3)
                    {
                        MessageBox.Show("Please select the corressponding element code in Rule Engine", SW.strCompanyName);
                        return;
                    }

                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "Element");
                    double InEmpty = 0.00;
                    try
                    {
                        for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
                        {
                            for (int j = 0; j < dt1.Rows.Count; j++)
                            {
                                if (Convert.ToDouble(FlxGrdSalaryProcess[i, j+3]) > 0)
                                {
                                    InEmpty = InEmpty + Convert.ToDouble(FlxGrdSalaryProcess[i, j + 3]);
                                }
                            }
                        }
                    }
                    catch (Exception)
                    {
                        MessageBox.Show("Please enter number format");
                        return;
                    }

                    if (InEmpty == 0.00)
                    {
                        MessageBox.Show("Please Process Atleast one Employee");
                        return;
                    }

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
                StrFlagtype = "Insert";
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

            if (BtnSubmit.Text == "&Submit")
            {
                DataTable dt2 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "CheckRepeat");
                if (dt2.Rows.Count > 0)
                {
                    if (Convert.ToInt32(dt2.Rows[0]["Data"]) > 0)
                    {
                        MessageBox.Show("Already Processed", SW.strCompanyName);
                        return;
                    }
                }
            }

            DataTable dt = new DataTable();
            System.Data.DataTable DtData = new System.Data.DataTable();
            System.Data.DataTable DtAllocate = new System.Data.DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EmpType", typeof(String)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(String)));
            DtData.Columns.Add(new DataColumn("AccYear", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(String)));


            int MonthNo = CmbMonth.SelectedIndex + 1;
            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            DataTable dt1 = new DataTable();
            dt1 = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, TxtYear.Text, "Element");

            for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                for (int j = 0; j < dt1.Rows.Count; j++)
                {
                    if (Convert.ToDouble(FlxGrdSalaryProcess[i, j+3]) > 0)
                    {
                        DRow = DtData.NewRow();
                        DRow["EmpType"] = Convert.ToString(CmbEmpType.Text);
                        DRow["LocationCode"] = Convert.ToString(TxtSLocationCode.Text);
                        DRow["PMonth"] = Convert.ToString(CmbMonth.Text);
                        DRow["MonthNo"] = MonthNo;
                        DRow["AccYear"] = MdlAuto.StrAccYear;
                        DRow["PYear"] = Convert.ToString(TxtYear.Text);
                        DRow["EmployeeCode"] = Convert.ToString(FlxGrdSalaryProcess[i, 1]);
                        DRow["ElementCode"] = Convert.ToString(FlxGrdSalaryProcess[0, j + 3]);
                        DRow["Amount"] = Convert.ToDouble(FlxGrdSalaryProcess[i, j + 3]);
                        DRow["UserId"] = MdlAuto.StrUserName;
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
            }

            dt = BL.InsertSalaryManualAmount(DtAllocate, Type);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxGrdSalaryProcess.Rows.Count = 1;
                FlxGrdSalaryProcess.Rows.Count = 2;
                SW.SetFunctionalrights("HR", "Salary Manual Entry");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.SWFormButtonStatus(this, "Save");
                CmbEmpType.SelectedIndex = -1;
                CmbMonth.Focus();
                TxtSLocationCode.Enabled = true;
                TxtYear.Enabled = true;
                CmbEmpType.Enabled = true;
                CmbMonth.Enabled = true;
                BtnProcess.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {
                FillGrid();
            }
        }

        private void FillGrid()
        {
            GrdAttendanceEntry.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectSalaryManualAmount(TxtSLocationCode.Text, CmbEmpType.Text, CmbMonth.Text, MdlAuto.StrAccYear, "FillGrid");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdAttendanceEntry.Rows.Add();
                    GrdAttendanceEntry.Rows[i].Cells[0].Value = dt.Rows[i]["LocationCode"].ToString();
                    GrdAttendanceEntry.Rows[i].Cells[1].Value = dt.Rows[i]["EmployeeType"].ToString();
                    GrdAttendanceEntry.Rows[i].Cells[2].Value = dt.Rows[i]["PMonth"].ToString();
                    GrdAttendanceEntry.Rows[i].Cells[3].Value = dt.Rows[i]["PYear"].ToString();
                    
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void GrdAttendanceEntry_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdAttendanceEntry.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdAttendanceEntry.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("HR", "Salary Manual Entry");
                        StrAction = "Update";
                        GrdAmountEntry.Rows.Clear();
                        DataTable dt = new DataTable();
                        DataTable dt1 = new DataTable();
                        DataTable dt2 = new DataTable();
                        dt = BL.SelectSalaryManualAmount(GrdAttendanceEntry.CurrentRow.Cells[0].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[1].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[2].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[3].Value.ToString(), "MovedSalary");
                        if (dt.Rows.Count > 0)
                        {
                            if (Convert.ToInt32(dt.Rows[0]["Data"]) > 0)
                            {
                                MessageBox.Show("Transaction Moved to Salary Process", SW.strCompanyName);
                            }
                        }
                        dt = BL.SelectSalaryManualAmount(GrdAttendanceEntry.CurrentRow.Cells[0].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[1].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[2].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[3].Value.ToString(), "SelectHD");
                        dt1 = BL.SelectSalaryManualAmount(GrdAttendanceEntry.CurrentRow.Cells[0].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[1].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[2].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[3].Value.ToString(), "SelectDt");
                        dt2 = BL.SelectSalaryManualAmount(GrdAttendanceEntry.CurrentRow.Cells[0].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[1].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[2].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[3].Value.ToString(), "UpdateElement");
                       
                        FlxGrdSalaryProcess.Cols.Count = 3;
                        for (int i = 0; i < dt2.Rows.Count; i++)
                        {
                            FlxGrdSalaryProcess.Cols.Add();
                            FlxGrdSalaryProcess[0, i + 3] = dt2.Rows[i]["Description"].ToString();
                        }
                        DataTable Found1 = new DataTable();
                        if (dt.Rows.Count > 0)
                        {
                            FlxGrdSalaryProcess.Rows.Count = 1;
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                TxtSLocationCode.Text = dt.Rows[i]["LocationCode"].ToString();
                                TxtSLocationName.Text = dt.Rows[i]["LocationName"].ToString();
                                CmbEmpType.Text = dt.Rows[i]["EmployeeType"].ToString();
                                CmbMonth.Text = dt.Rows[i]["PMonth"].ToString();
                                TxtYear.Text = dt.Rows[i]["PYear"].ToString();
                                FlxGrdSalaryProcess.Rows.Add();
                                FlxGrdSalaryProcess[i + 1, 1] = dt.Rows[i]["EmployeeCode"].ToString();
                                FlxGrdSalaryProcess[i + 1, 2] = dt.Rows[i]["EmployeeName"].ToString();
                                if (dt1.Rows.Count > 0)
                                {
                                    for (int j = 0; j < dt2.Rows.Count; j++)
                                    {
                                        Found1.Rows.Clear();
                                        var Results1 = from row in dt1.AsEnumerable()
                                                       where ((row.Field<string>("EmployeeCode") == Convert.ToString(dt.Rows[i]["EmployeeCode"]) && (row.Field<string>("Description") == Convert.ToString(dt2.Rows[j]["Description"]))))
                                                       select row;
                                        if (Results1.Any())
                                        {
                                            Found1 = Results1.CopyToDataTable();
                                        }
                                        if (Found1.Rows.Count > 0)
                                        {
                                            FlxGrdSalaryProcess[i + 1, j + 3] = Found1.Rows[0]["Amount"];
                                        }
                                        else
                                        {
                                            FlxGrdSalaryProcess[i + 1, j + 3] = "0.00";
                                        }
                                    }
                                }
                            }
                        }
                        SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                        FlxGrdSalaryProcess.AutoSizeCols();
                        tabControl1.SelectedTab = Add;
                        BtnProcess.Enabled = false;
                        TxtSLocationCode.Enabled = false;
                        TxtYear.Enabled = false;
                        CmbEmpType.Enabled = false;
                        CmbMonth.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdAttendanceEntry.CurrentCell.ColumnIndex == 5)
                    {

                        SW.SetFunctionalrights("HR", "Salary Manual Entry");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        DataTable dt = new DataTable();
                        dt = BL.SelectSalaryManualAmount(GrdAttendanceEntry.CurrentRow.Cells[0].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[1].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[2].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[3].Value.ToString(), "MovedSalary");
                        if (dt.Rows.Count > 0)
                        {
                            if (Convert.ToInt32(dt.Rows[0]["Data"]) > 0)
                            {
                                MessageBox.Show("Transaction Moved to Salary Process", SW.strCompanyName);
                                return;
                            }
                        }

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DeleteDtData = BL.SelectSalaryManualAmount(GrdAttendanceEntry.CurrentRow.Cells[0].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[1].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[2].Value.ToString(), GrdAttendanceEntry.CurrentRow.Cells[3].Value.ToString(), "Delete");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
             StrAction = "Cancel";
             if (SW.SWCallSave(this, StrAction))
             {
                 SW.SWCntrlsClear(this);
                 FlxGrdSalaryProcess.Rows.Count = 1;
                 FlxGrdSalaryProcess.Rows.Count = 2;
                 SW.SetFunctionalrights("HR", "Salary Manual Entry");
                 StrAction = "Save";
                 BtnSubmit.Text = "&Submit";
                 SW.SWFormButtonStatus(this, "Save");
                 CmbMonth.Enabled = true;
                 CmbEmpType.SelectedIndex = -1;
                 CmbMonth.Focus();
                 CmbEmpType.Enabled = true;
                 BtnProcess.Enabled = true;
                 TxtSLocationCode.Enabled = true;
                 TxtYear.Enabled = true;
                 CmbEmpType.Enabled = true;
                 CmbMonth.Enabled = true;
                 ShowCurrentMonthYear();
             }
        }

        private void FlxGrdSalaryProcess_KeyPressEdit(object sender, C1.Win.C1FlexGrid.KeyPressEditEventArgs e)
        {
            if (e.KeyChar != '0' && e.KeyChar != '1' && e.KeyChar != '2'
                && e.KeyChar != '3' && e.KeyChar != '4' && e.KeyChar != '5'
                && e.KeyChar != '6' && e.KeyChar != '7' && e.KeyChar != '8'
                && e.KeyChar != '9' && e.KeyChar != '.' && e.KeyChar != '\b')
            {
                e.Handled = true;
                return;
            }
        }

        private void FlxGrdSalaryProcess_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdSalaryProcess.ColSel == 1)
            {
                if (TxtSLocationName.Text != "")
                {
                    if (CmbEmpType.Text != "")
                    {
                        Callsearch("EmployeeMaster");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Select Employee Type", SW.strCompanyName);
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Name", SW.strCompanyName);
                }
            }
        }

        private void FlxGrdSalaryProcess_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (FlxGrdSalaryProcess.ColSel == 1)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (CmbEmpType.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Employee Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Location Name", SW.strCompanyName);
                    }
                }
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(FlxGrdSalaryProcess);
                SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
            }
            else if (e.KeyCode == Keys.F3)
            {
                for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
                {
                    if (Convert.ToString(FlxGrdSalaryProcess[i, 1]) == "")
                    {
                        MessageBox.Show("Employee Code Should not be empty");
                        return;
                    }
                }
                SW.C1RowInsert(FlxGrdSalaryProcess);
                SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
            }
            else if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
                {
                    if (Convert.ToString(FlxGrdSalaryProcess[i, 1]) == "")
                    {
                        MessageBox.Show("Employee Code Should not be empty");
                        return;
                    }
                }
                SW.SWFlexLastColRowGen(FlxGrdSalaryProcess, FlxGrdSalaryProcess.Cols.Count, 13);
            }
        }

        private void FlxGrdSalaryProcess_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (FlxGrdSalaryProcess.ColSel == 1)
                {
                    if (TxtSLocationName.Text != "")
                    {
                        if (CmbEmpType.Text != "")
                        {
                            Callsearch("EmployeeMaster");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SalaryManualAmount");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("Select Employee Type", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Location Name", SW.strCompanyName);
                    }
                }
            }
        }

    }
}
