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
    public partial class FrmEmpPayEleMap : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult;

        DataTable dt = new DataTable();

        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;

        public FrmEmpPayEleMap()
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

        



        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ElementCode":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster  WHERE ElementCode NOT IN (SELECT DISTINCT ElementCode  from Tbl_EmpPayEleMapDt WHERE PMonth='" + cmbmonth.Text + "' and PYear='" + txtyear.Text + "') ", "ElementCode", "ElementCode", "Description", this, "WHERE", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "ElementS":
                    if (CmbSMonth.SelectedIndex == -1 && txtSYear.Text=="")
                    {
                        SW.SWComSearch("select distinct a.ElementCode,b.Description,a.PMonth,a.PYear from Tbl_EmpPayEleMapHd a,Tbl_PayElementMaster b where a.ElementCode=b.ElementCode", "ElementS", "a.ElementCode", "b.Description", this, "where", "Element Code", "Element Name", "Desc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                    }
                    else
                    {

                        SW.SWComSearch("select a.ElementCode,b.Description,a.PMonth,a.PYear from Tbl_EmpPayEleMapHd a,Tbl_PayElementMaster b where a.ElementCode=b.ElementCode and a.PMonth='" + CmbSMonth.Text + "' and a.PYear='" + txtSYear.Text + "'", "ElementS", "a.ElementCode", "b.Description", this, "where", "Element Code", "Element Name", "Asc", "a.PMonth", "Month", "a.PYear", "Year", "", "", "", "", "", "", "", 0, "");
                    }
                    break;
                case "GrdElementCode":
                    SW.SWComSearch("select distinct ElementCode,Description from Tbl_PayElementMaster", "GrdElementCode", "ElementCode", "Description", this, "", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                case "GrdElementCalc":
                    SW.SWComSearch("select distinct A.ElementCode,B.Description from Tbl_ElementCalcFixHd A,Tbl_PayElementMaster B Where A.ElementCode=B.ElementCode", "GrdElementCalc", "A.ElementCode", "B.Description", this, "where", "Element Code", "Element Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ElementCode":
                    TxtElementCode.Text = FrmView.listvar;
                    txtElementName.Text = FrmView.ListSubVar;
                    break;
                case "ElementS":
                    TxtSElementCode.Text = FrmView.listvar;
                    TxtSElementName.Text = FrmView.ListSubVar;
                    con = SW.SwotConnection();
                    con.Open();
                    String StrSql = "";
                    if (CmbSMonth.SelectedIndex == -1 && txtSYear.Text == "")
                    {

                        StrSql = "select distinct ElementCode,PMonth,PYear from Tbl_EmpPayEleMapHd where ElementCode='" + FrmView.listvar + "'";
                    }
                    else
                    {
                        StrSql = "select ElementCode,PMonth,PYear from Tbl_EmpPayEleMapHd where ElementCode='" + FrmView.listvar + "'and PMonth='" + CmbSMonth.Text + "' and PYear='" + txtSYear.Text + "'";
                    }
                    cmd = new SqlCommand(StrSql, con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        GrdSElementCode.Rows.Clear();
                        while (TheReader.Read())
                        {
                            GrdSElementCode.Rows.Add();
                            GrdSElementCode.Rows[row].Cells[0].Value = TheReader["ElementCode"].ToString();
                            GrdSElementCode.Rows[row].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TheReader["ElementCode"].ToString());
                            GrdSElementCode.Rows[row].Cells[2].Value = TheReader["PMonth"].ToString();
                            GrdSElementCode.Rows[row].Cells[3].Value = TheReader["PYear"].ToString();
                            row += 1;
                        }
                    }
                    break;
                case "GrdElementCalc":
                    TxtSElementCode.Text=FrmView.listvar;
                    TxtSElementName.Text=FrmView.ListSubVar;
                    break;
                case "GrdElementCode":
                    int RowCount = GrdEmpPayEleMap.RowCount;
                    if ((GrdEmpPayEleMap.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdEmpPayEleMap, FrmView.listvar, 0))
                        {
                            RowCount = GrdEmpPayEleMap.RowCount;
                            GrdEmpPayEleMap.Rows.Add();
                            GrdEmpPayEleMap.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdEmpPayEleMap.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdEmpPayEleMap.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdEmpPayEleMap.CurrentCell = GrdEmpPayEleMap.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdEmpPayEleMap, FrmView.listvar, 0))
                        {
                            RowCount = GrdEmpPayEleMap.RowCount;
                            GrdEmpPayEleMap.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdEmpPayEleMap.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdEmpPayEleMap.CurrentRow.Cells[2].Selected = true;
                            GrdEmpPayEleMap.CurrentCell = GrdEmpPayEleMap.CurrentRow.Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Already Exist", SW.strCompanyName);
                        }
                    }
                    break;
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
            DataTable dt = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ElementCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PMonth", typeof(String)));
            DtData.Columns.Add(new DataColumn("PYear", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonthNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("EmpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PAFlag", typeof(String)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(String)));
            DtData.Columns.Add(new DataColumn("MonDaily", typeof(String)));
            DtData.Columns.Add(new DataColumn("TWDays", typeof(String)));
            DtData.Columns.Add(new DataColumn("App", typeof(String)));
            DtData.Columns.Add(new DataColumn("Revi", typeof(String)));
            DtData.Columns.Add(new DataColumn("PreAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            int MonthNo = cmbmonth.SelectedIndex + 1;
            for (int i = 0; i < GrdEmpPayEleMap.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["ElementCode"] = Convert.ToString(TxtElementCode.Text);
                DRow["PMonth"] = Convert.ToString(cmbmonth.Text);
                DRow["PYear"] = Convert.ToString(txtyear.Text);
                DRow["MonthNo"] = MonthNo;
                DRow["EmpCode"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[0].Value);
                DRow["PAFlag"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[2].Value);
                DRow["Amount"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[3].Value);
                DRow["MonDaily"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[4].Value);
                DRow["TWDays"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[5].Value);
                DRow["App"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[6].Value);
              String Approved =Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[7].Value);
                if (Approved=="True")
                {
                    DRow["Revi"] =1;
                }else
                {
                    DRow["Revi"] = 0;
                }
                DRow["PreAmount"] = Convert.ToString(GrdEmpPayEleMap.Rows[i].Cells[8].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            String ElementName = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TxtElementCode.Text);
            dt = BL.EmployeePayElementMapping(TxtElementCode.Text, cmbmonth.Text, txtyear.Text, MonthNo, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                //MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                GrdEmpPayEleMap.Rows.Clear();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtElementCode.Focus();
                txtyear.Text = DateTime.Now.Year.ToString();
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
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtElementCode.Text == "")
                {
                    MessageBox.Show("Element Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtElementCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdEmpPayEleMap))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdEmpPayEleMap.Rows.Clear();
                    StrAction = "Save";
                    ShowCurrentMonthYear();
                    TxtElementCode.Focus();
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
        private void ShowCurrentMonthYear()
        {
            string sMonth = DateTime.Now.ToString("MM");
                        string sYear = DateTime.Now.Year.ToString();
                        txtyear.Text = sYear;
                        if (sMonth == "01")
                        {
                            cmbmonth.SelectedIndex = 0;
                        }
                        else if (sMonth == "02")
                        {
                            cmbmonth.SelectedIndex = 1;
                        }
                        if (sMonth == "03")
                        {
                            cmbmonth.SelectedIndex = 2;
                        }
                        else if (sMonth == "04")
                        {
                            cmbmonth.SelectedIndex = 3;
                        } if (sMonth == "05")
                        {
                            cmbmonth.SelectedIndex = 4;
                        }
                        else if (sMonth == "06")
                        {
                            cmbmonth.Text = "JUN";
                        } if (sMonth == "07")
                        {
                            cmbmonth.Text = "JUL";
                        }
                        else if (sMonth == "08")
                        {
                            cmbmonth.Text = "AUG";
                        } if (sMonth == "09")
                        {
                            cmbmonth.Text = "SEP";
                        }
                        else if (sMonth == "10")
                        {
                            cmbmonth.Text = "OCT";
                        } if (sMonth == "11")
                        {
                            cmbmonth.Text = "NOV";
                        }
                        else if (sMonth == "12")
                        {
                            cmbmonth.Text = "DEC";
                        }
        }
        private void TbCtrlLeaveCalender_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlEmpPayEleMap.SelectedTab.Text == "Edit")
                {
                    //FillGrid();
                    //SW.SWCntrlsClear(this);
                    //TxtElementCode.Clear();
                    //txtElementName.Clear();
                    //TxtSElementCode.Clear();
                    //TxtSElementName.Clear();
                    //GrdEmpPayEleMap.Rows.Clear();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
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
            finally
            {
                //TheReader.Close();
                //con.Close();
                //TxtSElementCode.Focus();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSElementCode.Clear();
                TxtSElementName.Clear();
                CmbSMonth.SelectedIndex = -1;
                txtSYear.Clear();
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
                TxtSElementCode.Focus();
            }
        }

        

        private void GrdSLeaveCalender_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSElementCode);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSLeaveCalender_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSElementCode);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String ElementCode, String Type)
        {
            try
            {
                GrdEmpPayEleMap.Rows.Clear();
                DataTable SelectDtData = new DataTable();
                SelectDtData = BL.SelectEmployeePayElementMapping(Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value), Convert.ToString(GrdSElementCode.CurrentRow.Cells[2].Value), Convert.ToString(GrdSElementCode.CurrentRow.Cells[3].Value),Type);
                if (SelectDtData.Rows.Count > 0)
                {
                    for (int i = 0; i < SelectDtData.Rows.Count; i++)
                    {
                        GrdEmpPayEleMap.Rows.Add();
                        GrdEmpPayEleMap.Rows[i].Cells[0].Value = SelectDtData.Rows[i]["EmpCode"].ToString();
                        GrdEmpPayEleMap.Rows[i].Cells[1].Value = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", SelectDtData.Rows[i]["EmpCode"].ToString());
                        GrdEmpPayEleMap.Rows[i].Cells[2].Value = SelectDtData.Rows[i]["PAFlag"].ToString();
                        GrdEmpPayEleMap.Rows[i].Cells[3].Value = SelectDtData.Rows[i]["Amount"].ToString();
                        GrdEmpPayEleMap.Rows[i].Cells[4].Value = SelectDtData.Rows[i]["MonDaily"].ToString();
                        GrdEmpPayEleMap.Rows[i].Cells[5].Value = SelectDtData.Rows[i]["TWDays"].ToString();
                        GrdEmpPayEleMap.Rows[i].Cells[6].Value = SelectDtData.Rows[i]["App"].ToString();
                        String Chk = SelectDtData.Rows[i]["Revi"].ToString();
                        if (Chk == "0")
                        {
                            GrdEmpPayEleMap.Rows[i].Cells[7].Value = false;
                        }
                        else if (Chk == "1")
                        {
                            GrdEmpPayEleMap.Rows[i].Cells[7].Value = true ;
                        }
                        GrdEmpPayEleMap.Rows[i].Cells[8].Value = SelectDtData.Rows[i]["PreAmount"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSElementCode.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("Select Distinct ElementCode,PMonth,PYear From Tbl_EmpPayEleMapHd order By PMonth ", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    GrdSElementCode.Rows.Add();
                    GrdSElementCode.Rows[row].Cells[0].Value = TheReader["ElementCode"].ToString();
                    GrdSElementCode.Rows[row].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TheReader["ElementCode"].ToString());
                    GrdSElementCode.Rows[row].Cells[2].Value = TheReader["PMonth"].ToString();
                    GrdSElementCode.Rows[row].Cells[3].Value = TheReader["PYear"].ToString();
                    row += 1;
                }
            }
        }

        
        private void TxtElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update"))
                {
                    Callsearch("ElementCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpPayEleMap");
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

        
        
        private void TxtElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ElementCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpPayEleMap");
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

        private void TxtElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((StrAction == "Save" || StrAction == "Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ElementCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpPayEleMap");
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

       
        private void GrdSElementCode_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
              if (Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdSElementCode.CurrentCell.ColumnIndex == 4)
                    {
                        FrmEmpPayEleMap_Activated("", e);
                        StrAction = "Update";
                        
                        TxtElementCode.Text = Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value);
                        txtElementName.Text = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value));
                        cmbmonth.Text = Convert.ToString(GrdSElementCode.CurrentRow.Cells[2].Value);
                        txtyear.Text = Convert.ToString(GrdSElementCode.CurrentRow.Cells[3].Value);// SW.SWGetTblFld("Description", "Tbl_PayElementMaster", "ElementCode", Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value), "PMonth", Convert.ToString(GrdSElementCode.CurrentRow.Cells[2].Value), "PYear", Convert.ToString(GrdSElementCode.CurrentRow.Cells[3].Value)); 
                        DisplayDtTable(TxtElementCode.Text, "SelectDt");
                        TbCtrlEmpPayEleMap.SelectedTab = Add;
                        GrdEmpPayEleMap.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdSElementCode.CurrentCell.ColumnIndex == 5)
                    {
                        FrmEmpPayEleMap_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectEmployeePayElementMapping(Convert.ToString(GrdSElementCode.CurrentRow.Cells[0].Value), Convert.ToString(GrdSElementCode.CurrentRow.Cells[2].Value), Convert.ToString(GrdSElementCode.CurrentRow.Cells[3].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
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
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void chkRevision_CheckedChanged(object sender, EventArgs e)
        {
            int ReviNo = 0;
            String RevisionNo = SW.SWGet_Name("RevisionNo", "Tbl_ElementCalcFixHd", "ElementCode", TxtElementCode.Text);
            String ReviDate = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
            if (RevisionNo == "" || RevisionNo == "0")
            {
                ReviNo = 1;
            }
            else
            {
                 ReviNo = Convert.ToInt32(RevisionNo);
                 ReviNo = ReviNo + 1;
            }
         }

        private void TxtSElementCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ElementS");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpPayEleMap");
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

        private void TxtSElementCode_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSElementCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ElementS");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpPayEleMap");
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

        private void TxtSElementCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ElementS");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "EmpPayEleMap");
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

        private void TxtSElementCode_Leave(object sender, EventArgs e)
        {
            LblEleHlp.Visible = false;            
        }       
       
        private void TxtElementCode_Enter(object sender, EventArgs e)
        {
            lbhelp.Visible = true;
        }

        private void TxtElementCode_Leave(object sender, EventArgs e)
        {
            lbhelp.Visible = false;
            try
            {
                if (TxtElementCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        int MonthNo = cmbmonth.SelectedIndex + 1;
                        if (SW.ChkRepeatDataThree("Tbl_EmpPayEleMapHd", "ElementCode", TxtElementCode.Text, "MonthNo", MonthNo.ToString(), "PYear", txtyear.Text) == false)
                        {
                            TxtElementCode.Clear();
                            txtElementName.Clear();
                            TxtElementCode.Focus();
                            MessageBox.Show("Element Code Already Exists in this Month", CompanyName);
                            return;
                        }
                        GrdEmpPayEleMap.Rows.Clear();
                        con = SW.SwotConnection();
                        con.Open();
                        cmd = new SqlCommand("SELECT EmployeeCode,EmployeeName FROM Tbl_EmployeeMaster WHERE WorkingStatus='Active'", con);
                        TheReader = cmd.ExecuteReader();
                        int row = 0;
                        if (TheReader.HasRows)
                        {
                            while (TheReader.Read())
                            {
                                GrdEmpPayEleMap.Rows.Add();
                                GrdEmpPayEleMap.Rows[row].Cells[0].Value = TheReader["EmployeeCode"].ToString();
                                GrdEmpPayEleMap.Rows[row].Cells[1].Value = TheReader["EmployeeName"].ToString();
                                GrdEmpPayEleMap.Rows[row].Cells[2].Value = "Percentage";
                                GrdEmpPayEleMap.Rows[row].Cells[4].Value = "D";
                                GrdEmpPayEleMap.Rows[row].Cells[5].Value = "Worked days";
                                GrdEmpPayEleMap.Rows[row].Cells[6].Value = "No";
                                int index = cmbmonth.SelectedIndex - 1;
                                if (index == -1)
                                {
                                    index = 11;
                                }
                                String MonthName = cmbmonth.Items[index].ToString();
                                String EmpCode = TheReader["EmployeeCode"].ToString();
                                //String Amount = SW.SWGetTblFld("Amount", "Tbl_EmpPayEleMapDt", "ElementCode", TxtElementCode.Text, "PMonth", MonthName, "PYear", txtyear.Text);
                                //String Amount = SW.SWGetTblFldExa("Amount", "Tbl_EmpPayEleMapDt", "ElementCode", TxtElementCode.Text, "PMonth", MonthName, "PYear", txtyear.Text, "EmpCode", EmpCode, "", "");
                                GrdEmpPayEleMap.Rows[row].Cells[8].Value = SW.SWGetTblFldExa("Amount", "Tbl_EmpPayEleMapDt", "ElementCode", TxtElementCode.Text, "PMonth", MonthName, "PYear", txtyear.Text, "EmpCode", EmpCode, "", "");
                                row += 1;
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
        private void FrmEmpPayEleMap_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdEmpPayEleMap);
                SW.SWRowHeaderNo(GrdEmpPayEleMap);
                SW.SWGridColor(GrdSElementCode);
                SW.SWRowHeaderNo(GrdSElementCode);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                ShowCurrentMonthYear();
                FillGrid();
                TxtElementCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmEmpPayEleMap_FormClosing(object sender, FormClosingEventArgs e)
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

        private void FrmEmpPayEleMap_KeyPress(object sender, KeyPressEventArgs e)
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
                //SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdEmpPayEleMap_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (TxtElementCode.Text != "")
                {

                    if (GrdEmpPayEleMap.RowCount > 1)
                    {
                        LblDeleteRow.Visible = true;
                    }
                    else
                    {
                        LblDeleteRow.Visible = false;
                    }
                    LblInsertRow.Visible = true;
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

        private void GrdEmpPayEleMap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdEmpPayEleMap);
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

                if (txtSYear.Text != "" && CmbSMonth.Text != "")
                {

                    if (txtSYear.Text != "")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        cmd = new SqlCommand("SELECT ElementCode,PMonth,PYear FROM  Tbl_EmpPayEleMapHd Where PMonth='" + CmbSMonth.Text + "' and PYear='" + txtSYear.Text + "'  ", con);
                        TheReader = cmd.ExecuteReader();
                        int row = 0;
                        if (TheReader.HasRows)
                        {
                            GrdSElementCode.Rows.Clear();
                            while (TheReader.Read())
                            {
                                GrdSElementCode.Rows.Add();
                                GrdSElementCode.Rows[row].Cells[0].Value = TheReader["ElementCode"].ToString();
                                GrdSElementCode.Rows[row].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TheReader["ElementCode"].ToString());
                                GrdSElementCode.Rows[row].Cells[2].Value = TheReader["PMonth"].ToString();
                                GrdSElementCode.Rows[row].Cells[3].Value = TheReader["PYear"].ToString();
                                row += 1;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Record not found", CompanyName);
                            GrdSElementCode.Rows.Clear();
                            GrdSElementCode.Rows.Clear();
                            TxtSElementCode.Clear();
                            TxtSElementName.Clear();
                            //CmbSMonth.SelectedIndex= -1;
                            //txtSYear.Clear();


                        }
                    }
                    else
                    {
                        MessageBox.Show("Year Should not be Empty", CompanyName);
                        txtSYear.Focus();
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            int j=GrdEmpPayEleMap.RowCount;
            int i;
            for (i = 0; i < j-1; i++)
            {
                if (txtvalue.Text != "0")
                {
                    GrdEmpPayEleMap.Rows[i].Cells[3].Value = txtvalue.Text;
                }
                if (chkAmount.Checked == true)
                {
                    GrdEmpPayEleMap.Rows[i].Cells[2].Value = "Amount";
                }
                if (chkAmount.Checked == true)
                {
                    GrdEmpPayEleMap.Rows[i].Cells[4].Value = "M";
                }
                if (chktotal.Checked == true)
                {
                    GrdEmpPayEleMap.Rows[i].Cells[5].Value = "Total days";
                }
                if (chkdeduction.Checked == true)
                {
                    GrdEmpPayEleMap.Rows[i].Cells[6].Value = "Yes";
                }
            }

            
            
        }

        private void txtSYear_Leave(object sender, EventArgs e)
        {
            try
            {
                if (CmbSMonth.Text != "" && txtSYear.Text != "")
                {
                    if (txtSYear.Text != "")
                    {
                        con = SW.SwotConnection();
                        con.Open();
                        cmd = new SqlCommand("SELECT ElementCode,PMonth,PYear FROM  Tbl_EmpPayEleMapHd Where PMonth='" + CmbSMonth.Text + "' and PYear='" + txtSYear.Text + "'  ", con);
                        TheReader = cmd.ExecuteReader();
                        int row = 0;
                        if (TheReader.HasRows)
                        {
                            GrdSElementCode.Rows.Clear();
                            while (TheReader.Read())
                            {
                                GrdSElementCode.Rows.Add();
                                GrdSElementCode.Rows[row].Cells[0].Value = TheReader["ElementCode"].ToString();
                                GrdSElementCode.Rows[row].Cells[1].Value = SW.SWGet_Name("Description", "Tbl_PayElementMaster", "ElementCode", TheReader["ElementCode"].ToString());
                                GrdSElementCode.Rows[row].Cells[2].Value = TheReader["PMonth"].ToString();
                                GrdSElementCode.Rows[row].Cells[3].Value = TheReader["PYear"].ToString();
                                row += 1;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Record not found", CompanyName);
                            GrdSElementCode.Rows.Clear();
                            TxtSElementCode.Clear();
                            TxtSElementName.Clear();
                            //CmbSMonth.SelectedIndex = -1;
                            //txtSYear.Clear();
                        }

                    }
                    else
                    {
                        MessageBox.Show("Year Should not be Empty", CompanyName);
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
                TxtSElementCode.Clear();
                TxtSElementName.Clear();
                TheReader.Close();
                con.Close();
            }
        }

        private void TxtSElementCode_Enter(object sender, EventArgs e)
        {
            LblEleHlp.Visible = true;
        }

        private void GrdEmpPayEleMap_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdEmpPayEleMap.CurrentCell.ColumnIndex == 3)
                {
                    for (int i = 0; i < GrdEmpPayEleMap.RowCount - 1; i++)
                    {
                        String PERCENTAGE = Convert.ToString(GrdEmpPayEleMap.CurrentRow.Cells[2].Value);
                        Double Per = Convert.ToDouble(GrdEmpPayEleMap.CurrentRow.Cells[3].Value);
                        if (PERCENTAGE == "Percentage" && Per > 100.00)
                        {
                            MessageBox.Show("Percentage should be less than 100", CompanyName);
                            GrdEmpPayEleMap.CurrentRow.Cells[3].Value = 0.00;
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

        private void FrmEmpPayEleMap_Activated(object sender, EventArgs e)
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
