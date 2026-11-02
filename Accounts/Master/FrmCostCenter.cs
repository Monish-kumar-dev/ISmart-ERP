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
    public partial class FrmCostCenter : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, ShortName, TmpInc;
        
        DataTable dt = new DataTable();
        DataTable dt1 = new DataTable();

        SqlConnection con;
        SqlCommand cmd;

        public FrmCostCenter()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtSCostCateName.ForeColor = Color.Gray;
            TxtSCostCateName.Text = "Press F1 For Help";
            this.TxtSCostCateName.Leave += new System.EventHandler(this.TxtSCostCateName_Leave);
            this.TxtSCostCateName.Enter += new System.EventHandler(this.TxtSCostCateName_Enter);
            TxtSSubCatName.ForeColor = Color.Gray;
            TxtSSubCatName.Text = "Press F1 For Help";
            this.TxtSSubCatName.Leave += new System.EventHandler(this.TxtSSubCatName_Leave);
            this.TxtSSubCatName.Enter += new System.EventHandler(this.TxtSSubCatName_Enter);
            TxtSCostCenterCode.ForeColor = Color.Gray;
            TxtSCostCenterCode.Text = "Press F1 For Help";
            this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
            this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);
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

        private void AutoCostCenterCode()
        {
            if (StrAction == "Save")
            {
                if (TxtLocationCode.Text != "")
                {
                    string str1;
                    string TmpStr;
                    con = SW.SwotConnection();
                    con.Open();
                    str1 = "select MAX(IncNo) INCNO from Tbl_CostCenter where ShortName='"+ ShortName +"'";
                    cmd = new SqlCommand(str1, con);
                    SqlDataReader dr = cmd.ExecuteReader();
                    while (dr.Read())
                    {
                        TmpStr = dr["IncNo"].ToString();
                        if (TmpStr == "0" || TmpStr == "" || TmpStr == null)
                        {
                            TmpInc = "001";
                            String OperationCode = ShortName + "-C" + TmpInc;
                            TxtCostCenterCode.Text = OperationCode.ToString();
                        }
                        else
                        {
                            TmpInc = Convert.ToString(string.Format("{0:D3}", Convert.ToInt64(TmpStr) + 1));
                            String OperationCode = ShortName + "-C" + TmpInc.ToString();
                            TxtCostCenterCode.Text = OperationCode.ToString();
                        }
                    }
                    SW.SwotConnection().Close();
                }
            }

        }       

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //case "CostCenter":
                //    SW.SWComSearch("select distinct CostCenterCode,CostCenterName from Tbl_CostCenter", "CostCenter", "CostCenterCode", "CostCenterName", this, "", "Cost Center Code", "Cost Center Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "Location":
                    //SW.SWComSearch("select distinct LocationCode,LocationName,CostCategory,StateCode,StateName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "CostCategory", "Cost Category", "StateCode", "State Code", "StateName", "State Name", "", "", "", "", "", 0, "");
                    SW.SWComSearch("[AccountMasterCallsearch]", "LocationCostCenter", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                case "CostCategory":
                    //SW.SWComSearch("select SubCatCode,SubCatName from SubCategory ", "CostCategory", "SubCatCode", "SubCatName", this, "", "SubCat Code", "SubCat Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("[AccountMasterCallsearch]", "SubCatCostCenter", "CostCategory", "", "", "", "", "", "", "", "", "");
                    break;
                //case "CostCategory1":
                //    SW.SWComSearch("select distinct CostCategoryCode,CostCategoryName from Tbl_CostCategory", "CostCategory1", "CostCategoryCode", "CostCategoryName", this, "", "Cost Category Code", "Cost Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                //case "CostCategoryS":
                //    SW.SWComSearch("select distinct CostCategoryCode,CostCategoryName from Tbl_CostCategory", "CostCategoryS", "CostCategoryCode", "CostCategoryName", this, "", "Cost Category Code", "Cost Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "CostCenter":

                    /*string str = " select distinct CostCenterCode,CostCenterName from Tbl_CostCenter where 1=1 ";

                    if (TxtSCostCateName.Text != "Press F1 For Help")
                    {
                        str = str + "and" + " " + "CostCategoryName=" + "'" + TxtSCostCateName.Text + "'";
                    }
                    if (TxtSSubCatName.Text != "Press F1 For Help")
                    {
                        str = str + "and" + " " + "SubCatName=" + "'" + TxtSSubCatName.Text + "'";
                    }

                    SW.SWComSearch(str, "CostCenter", "CostCenterCode", "CostCenterName", this, "Where", "CostCenter Code", "CostCenter Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");*/
                    SW.SWComSearch("[AccountMasterCallsearch]", "AccountCostCenterr", "CostCenter", TxtSCostCateName.Text, TxtSSubCatName.Text, "", "", "", "", "", "", "");
                    break;
                case "CostCategoryS":

                    /*string str1 = " select  distinct CostCategoryName,CostCategoryCode from Tbl_CostCenter where 1=1";

                    if (TxtSCostCenterCode.Text != "Press F1 For Help")
                    {
                        str1 = str1 + "and" + " " + "CostCenterCode=" + "'" + TxtSCostCenterCode.Text + "'";
                    }
                    if (TxtSSubCatName.Text != "Press F1 For Help")
                    {
                        str1 = str1 + "and" + " " + "SubCatName=" + "'" + TxtSSubCatName.Text + "'";
                    }

                    SW.SWComSearch(str1, "CostCategoryS", "CostCategoryName", "CostCategoryCode", this, "Where", "CostCategory Name", "CostCategory Code", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");*/
                    SW.SWComSearch("[AccountMasterCallsearch]", "AccountCostCenter", "CostCategoryS", TxtSCostCenterCode.Text, TxtSSubCatName.Text, "", "", "", "", "", "", "");
                    break;
                case "CostCategory11":

                    /*string str2 = "Select distinct SubCatName,SubCatCode from Tbl_CostCenter where 1=1";

                    if (TxtSCostCenterCode.Text != "Press F1 For Help")
                    {
                        str2 = str2 + "and" + " " + "CostCenterCode=" + "'" + TxtSCostCenterCode.Text + "'";
                    }
                    if (TxtSCostCateName.Text != "Press F1 For Help")
                    {
                        str2 = str2 + "and" + " " + "CostCategoryName=" + "'" + TxtSCostCateName.Text + "'";
                    }

                    SW.SWComSearch(str2, "CostCategory11", "SubCatName", "SubCatCode", this,"Where", "SubCat Name", "SubCat Code", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");*/
                    SW.SWComSearch("[AccountMasterCallsearch]", "AccountCostCategory11", "CostCategory11", TxtSCostCenterCode.Text, TxtSCostCateName.Text, "", "", "", "", "", "", "");
                    break;
                //case "State":
                //    SW.SWComSearch("select distinct StateCode,StateName from Tbl_State", "State", "StateCode", "StateName", this, "", "State Code", "State Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                //    break;
                case "EmployeeList":
                    //SW.SWComSearch("Select distinct b.EmployeeCode,b.EmployeeName,a.Departmentname from Tbl_DepartmentMaster A JOIN Tbl_EmployeeMaster B On A.DepartmentCode=B.DepartmentCode and EmployeeType<>'CONTRACT' and B.WorkingStatus='Active'", "EmployeeList", "b.EmployeeCode", "b.EmployeeName", this, "where", "Employee Code", "Employee Name", "Desc", "a.Departmentname", "Department", "", "", "", "", "", "", "", "", "", 0, "");
                    SW.SWComSearch("[AccountMasterCallsearch]", "EmployeeCostCenter", "EmployeeList", "", "", "", "", "", "", "", "", "");
                    break;

            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CostCenter":
                    TxtSCostCenterCode.Text = FrmViewNew.listvar;
                    break;
                case "CostCategory":
                    txtSubCatName.Text = FrmViewNew.ListSubVar;
                    txtSubCatCode.Text = FrmViewNew.listvar;
                    TxtCostCategoryCode.Text = SW.SWGet_Name("CostCategoryCode", "SubCategory", "SubCatCode", txtSubCatCode.Text);
                    string s = SW.SWGet_Name("CostCategoryCode", "SubCategory", "SubCatCode", txtSubCatCode.Text);
                    TxtCostCategoryName.Text = SW.SWGet_Name("CostCategoryName", "Tbl_CostCategory", "CostCategoryCode",s);
                    break;
                case "CostCategory1":
                   // TxtCostCategoryName.Text = FrmViewNew.ListSubVar;
                  
                    break;
                case "CostCategoryS":
                    TxtSCostCateName.Text = FrmViewNew.listvar;
                   // TxtCostCategoryCode.Text = FrmViewNew.listvar;
                    break;
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    txtStateCode.Text = FrmViewNew.ListSubVar2;
                    txtStateName.Text = FrmViewNew.ListSubVar3;
                    ShortName = SW.SWGet_Name("LocationShortName", "Tbl_Location", "LocationCode", FrmViewNew.listvar);                   
                    AutoCostCenterCode();
                    break;
                case "CostCategory11":
                    TxtSSubCatName.Text = FrmViewNew.listvar;
                     break;
                case "EmployeeList":
                     int CurRow = gridSubCost.RowSel;
                     if (SW.SWFlexGridCheckReapted(gridSubCost, FrmViewNew.listvar, 1))
                     {
                         gridSubCost[CurRow, 1] = FrmViewNew.listvar;
                         gridSubCost[CurRow, 2] = FrmViewNew.ListSubVar;
                         gridSubCost[CurRow, 3] = FrmViewNew.ListSubVar1;
                         gridSubCost.Col = 3;
                         SW.SWRowHeaderNocomp(gridSubCost);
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
                InsertCostCategory(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCostCategory(StrFlagtype);
            }
        }

        private void InsertCostCategory(String Type)
        {
            if (Type == "Insert")
            {
               // AutoCostCenterCode();
            }
            dt.Rows.Clear();

            System.Data.DataTable DtData = new System.Data.DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));

            foreach (var item in ChkListCat.CheckedItems)
            {
                var row = (item as DataRowView).Row;
                DRow = DtData.NewRow();
                DRow["LocationCode"] = row["LocationCode"];
                DtData.Rows.Add(DRow);
            }
            //  DtData = BL.SupplierSpendRpt("", "", "", "", "", "", XML, "YearWise");
            DataSet DS = new DataSet();
            DS.Tables.Add(DtData);
            string XML = DS.GetXml();

            DataTable DtDataa = new DataTable();
            DataRow DRoww = null;
            DtDataa.Columns.Add(new DataColumn("CostCenterCode", typeof(String)));
            DtDataa.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            DtDataa.Columns.Add(new DataColumn("S_No", typeof(int)));
            for (int i = 1; i < gridSubCost.Rows.Count - 1; i++)
            {
                DRoww = DtDataa.NewRow();
                DRoww["CostCenterCode"] = TxtCostCenterCode.Text;
                DRoww["EmployeeCode"] = gridSubCost[i + 1, 1].ToString();
                DRoww["S_No"] = i + 1;
                DtDataa.Rows.Add(DRoww);

            }
            dt = BL.CostCenter(ShortName, TxtCostCenterCode.Text, TxtCostCenterName.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, txtStateCode.Text, txtStateName.Text, TxtLocationCode.Text,TxtCostCategoryCode.Text,txtSubCatCode.Text,TxtCostCategoryName.Text,txtSubCatName.Text, XML,DtDataa);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Accounts", "Cost Center");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                Emp1();

                gridSubCost.Rows.Count = 1;
               // AutoCostCenterCode();
                TxtLocationCode.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectCostCenter("", "CostCentreAutoComplete","","");
                SW.SWSetAutoCompleteTextBox(TxtCostCenterName, DtSelect);
                ListLocation();
                //*****//
                gridSubCost.Rows.Count = 2;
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
                if (TxtCostCenterCode.Text == "")
                {
                    MessageBox.Show("Cost Center Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCostCenterCode.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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
                    SW.SetFunctionalrights("Accounts", "Cost Center");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    gridSubCost.Rows.Count = 1;
                    //AutoCostCenterCode();
                    TxtLocationCode.Focus();
                    Emp1();
                    gridSubCost.Rows.Count = 2;
                    ListLocation();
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
                TxtSCostCenterCode.Clear();
                TxtSCostCateName.Clear();
                TxtSSubCatName.Clear();
                FillGrid1();
                Emp1();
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
           // GrdCostCenter.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectCostCenter("", "EditFill","","");
            if (selectDtData.Rows.Count > 0)
            {
                //for (int i = 0; i < selectDtData.Rows.Count; i++)
                //{
                //    GrdCostCenter.Rows.Add();
                //    GrdCostCenter.Rows[i].Cells[0].Value = selectDtData.Rows[i]["CostCenterCode"].ToString();
                //    GrdCostCenter.Rows[i].Cells[1].Value = selectDtData.Rows[i]["CostCenterName"].ToString();
                //    GrdCostCenter.Rows[i].Cells[2].Value = selectDtData.Rows[i]["CostCategoryName"].ToString();
                //    GrdCostCenter.Rows[i].Cells[3].Value = selectDtData.Rows[i]["SubCatName"].ToString();
                //}
                GrdCostCenter.AutoGenerateColumns = false;
                GrdCostCenter.DataSource = selectDtData;
            }
            else
            {
                GrdCostCenter.AutoGenerateColumns = false;
                GrdCostCenter.DataSource = selectDtData;
                GrdCostCenter.Refresh();
            }
        }
        private void FillGrid1()
        {
            
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectCostCenter("", "EditFill1", "", "");
            if (selectDtData.Rows.Count > 0)
            {
                GrdCostCenter.AutoGenerateColumns = false;
                GrdCostCenter.DataSource = selectDtData;
            }
            else
            {
                GrdCostCenter.AutoGenerateColumns = false;
                GrdCostCenter.DataSource = selectDtData;
                GrdCostCenter.Refresh();
            }
        }

   

        private void TxtCostCategory_TextChanged(object sender, EventArgs e)
        {
            AutoCostCenterCode();
        }

        private void TxtCostCategory_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                AutoCostCenterCode();
                LblF1.Visible = false;
            }
        }

        private void TxtCostCategory_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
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

        private void TxtCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtCostCenterCode_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCostCenterCode.Text != "")
                {
                    if (StrAction == "Save")
                    {
                        if (SW.ChkRepeatData("Tbl_CostCenter", "CostCenterCode", TxtCostCenterCode.Text) == false)
                        {
                            TxtCostCenterCode.Text = "";
                            TxtCostCenterCode.Focus();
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

        private void TxtCostCenterName_Validated(object sender, EventArgs e)
        {

        }

        private void TxtCostCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
                        FrmV.ShowDialog(this);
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

        private void TxtCostCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtCostCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtLocationCode, LblF1, 0);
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

        private void TxtSCostCenterCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CostCenter");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSCostCenterCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCostCenterCode.Text == "Press F1 For Help")
                {
                    TxtSCostCenterCode.Text = "";
                    TxtSCostCenterCode.ForeColor = Color.Black;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCenter");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSCostCenterCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCenter");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSCostCenterCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCostCenterCode.Text.Length == 0)
                {
                    TxtSCostCenterCode.Text = "Press F1 For Help";
                    TxtSCostCenterCode.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCenterCode_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSCostCenterCode.Text != "")
            //    {
            //        GrdCostCenter.Rows.Clear();
            //        DataTable selectDtData = new DataTable();
            //        selectDtData = BL.SelectCostCenter(TxtSCostCenterCode.Text, "Select","","");
            //        if (selectDtData.Rows.Count > 0)
            //        {
            //            for (int i = 0; i < selectDtData.Rows.Count; i++)
            //            {
            //                GrdCostCenter.Rows.Add();
            //                GrdCostCenter.Rows[i].Cells[0].Value = selectDtData.Rows[i]["CostCenterCode"].ToString();
            //                GrdCostCenter.Rows[i].Cells[1].Value = selectDtData.Rows[i]["CostCenterName"].ToString();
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
            DataTable selectDtData = new DataTable();
            GrdCostCenter.AutoGenerateColumns = false;
            GrdCostCenter.DataSource = selectDtData;
        }

        private void TxtCostCenterCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCostCenter_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cost Center", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Cost Center", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void FrmCostCenter_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Accounts", "Cost Center");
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

        private void FrmCostCenter_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCostCenter_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWGridColor(GrdCostCenter);
                SW.SWRowHeaderNo(GrdCostCenter);
                SW.SetFunctionalrights("Accounts", "Cost Center");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                Emp1();
                // AutoCostCenterCode();
                gridSubCost.Rows.Count = 2;
                TxtLocationCode.Focus();
                //***Auto Complete
                DataTable DtSelect = new DataTable();
                DtSelect = BL.SelectCostCenter("", "CostCentreAutoComplete","","");
                SW.SWSetAutoCompleteTextBox(TxtCostCenterName, DtSelect);
                ListLocation();
                //*****//
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ListLocation()
        {
            ChkListCat.DataSource = null;
            DataTable DtSelect = new DataTable();
            DtSelect = BL.SelectCostCenter("", "Location", "", "");
            ChkListCat.DataSource = DtSelect;
            ChkListCat.DisplayMember = "LocationName";
            ChkListCat.ValueMember = "LocationCode";
        }

        private void GrdCostCenter_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdCostCenter.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdCostCenter.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Accounts", "Cost Center");
                        //FrmCostCenter_Activated("", e);
                        StrAction = "Update";
                        TxtCostCenterCode.Text = Convert.ToString(GrdCostCenter.CurrentRow.Cells[0].Value);
                        TxtCostCenterName.Text = Convert.ToString(GrdCostCenter.CurrentRow.Cells[1].Value);
                        DataTable SelectData = new DataTable();
                        SelectData = BL.DeleteCostCenter(Convert.ToString(GrdCostCenter.CurrentRow.Cells[0].Value), "Select","","");
                        TxtLocationCode.Text = SelectData.Rows[0]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        ShortName = SelectData.Rows[0]["ShortName"].ToString();
                        txtStateCode.Text=SelectData.Rows[0]["StateCode"].ToString();
                        txtStateName.Text=SelectData.Rows[0]["StateName"].ToString();
                        txtSubCatCode.Text = SelectData.Rows[0]["SubCatCode"].ToString();
                        txtSubCatName.Text = SW.SWGet_Name("SubCatName", "SubCategory", "SubCatCode", txtSubCatCode.Text);
                        TxtCostCategoryCode.Text = SW.SWGet_Name("CostCategoryCode", "SubCategory", "SubCatCode", txtSubCatCode.Text);
                        string s = SW.SWGet_Name("CostCategoryCode", "SubCategory", "SubCatCode", txtSubCatCode.Text);
                        TxtCostCategoryName.Text = SW.SWGet_Name("CostCategoryName", "Tbl_CostCategory", "CostCategoryCode", s);
                        DisplayHeaderTable(Convert.ToString(GrdCostCenter.CurrentRow.Cells[0].Value), "SelectEmployeeList");


                        SelectData = BL.DeleteCostCenter(Convert.ToString(GrdCostCenter.CurrentRow.Cells[0].Value), "SelectDt", "", "");
                        int[] sa = new int[ChkListCat.Items.Count];
                        int i = 0;
                        foreach (var item in ChkListCat.Items)
                        {
                            var row = (item as DataRowView).Row;
                            int count = SelectData.AsEnumerable()
                                         .Count(Data => Data.Field<string>("LocationCode") == Convert.ToString(row["LocationCode"]));
                            if (count == 1)
                            {
                                sa[i] = count;
                            }
                            else
                            {
                                sa[i] = 0;
                            }
                            i++;
                        }

                        for (int j = 0; j < sa.Length; j++)
                        {
                            ChkListCat.SetItemChecked(j, Convert.ToBoolean(sa[j]));
                        }
                        tbcCostCenter.SelectedTab = Add;
                        BtnSubmit.Text = "&Update";
                        TxtCostCenterCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");

                    }
                    else if (GrdCostCenter.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Accounts", "Cost Center");
                        //FrmCostCenter_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteCostCenter(Convert.ToString(GrdCostCenter.CurrentRow.Cells[0].Value), "Delete","","");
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
                                DtSelect = BL.SelectCostCenter("", "CostCentreAutoComplete","","");
                                SW.SWSetAutoCompleteTextBox(TxtCostCenterName, DtSelect);
                                //*****//
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SetFunctionalrights("Accounts", "Cost Center");
                            SW.SWFormButtonStatus(this, "Save");
                            //AutoCostCenterCode();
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


        public void DisplayHeaderTable(String SerielNo, String Type)
        {
            gridSubCost.Rows.Count = 1;
            DataTable DT = new DataTable();
            DT = BL.DeleteCostCenter(SerielNo, Type, "", "");
            if (DT.Rows.Count > 0)
            {
                gridSubCost.Rows.Count = 1;
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    gridSubCost.Rows.Add();
                    gridSubCost[i + 1, 1] = DT.Rows[i]["EmployeeCode"].ToString();
                    gridSubCost[i + 1, 2] = DT.Rows[i]["EmployeeName"].ToString();
                    gridSubCost[i + 1, 3] = DT.Rows[i]["DepartmentName"].ToString();

                }
                SW.SWRowHeaderNocomp(gridSubCost);
            }
            else
            {
                gridSubCost.Rows.Count = 2;
            }
        }

        private void GrdCostCenter_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCenter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCostCenter_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCostCenter);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCenterName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }


        private void txtStateName_KeyDown(object sender, KeyEventArgs e)
        {
             try
            {
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtStateName_KeyPress(object sender, KeyPressEventArgs e)
        {
             try
            {
               e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSubCatName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CostCategory");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
            FrmV.ShowDialog(this);
        }

        private void txtSubCatName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCategory");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void txtSubCatName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCategory");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtCostCategoryName_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("CostCategory1");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtSubCatName_Leave(object sender, EventArgs e)
        {
            try
            {
                HelpL6.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCategoryName_Leave(object sender, EventArgs e)
        {
            try
            {
             // LblHelp5.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSubCatName_Enter(object sender, EventArgs e)
        {
            try
            {

                SW.VisibleF1Hlp(txtSubCatName, HelpL6, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCategoryName_Enter(object sender, EventArgs e)
        {
            try
            {
               // SW.VisibleF1Hlp(TxtCostCategoryName, LblHelp5, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCostCategoryName_DoubleClick(object sender, EventArgs e)
        {
            //Callsearch("CostCategory1");
            //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
            //FrmV.ShowDialog(this);
        }

        private void TxtCostCategoryName_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("CostCategory1");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //            e.Handled = true;
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSCostCateName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CostCategoryS");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
            FrmV.ShowDialog(this);
        }

        private void TxtSCostCateName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCostCateName.Text == "Press F1 For Help")
                {
                    TxtSCostCateName.Text = "";
                    TxtSCostCateName.ForeColor = Color.Black;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCateName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCostCateName.Text.Length == 0)
                {
                    TxtSCostCateName.Text = "Press F1 For Help";
                    TxtSCostCateName.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostCateName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCategoryS");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSCostCateName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCategoryS");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSSubCatName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CostCategory11");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
            FrmV.ShowDialog(this);
        }

        private void TxtSSubCatName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("CostCategory11");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSSubCatName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CostCategory11");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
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

        private void TxtSSubCatName_Enter(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSubCatName.Text == "Press F1 For Help")
                {
                    TxtSSubCatName.Text = "";
                    TxtSSubCatName.ForeColor = Color.Black;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSubCatName_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtSSubCatName.Text.Length == 0)
                {
                    TxtSSubCatName.Text = "Press F1 For Help";
                    TxtSSubCatName.ForeColor = Color.LightGray;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emp();
            Fill();
            Emp1();
        }
        private void Fill()
        {
            try
            {
                dt = BL.SelectCostCenter(TxtSCostCenterCode.Text, "BtnProcess", TxtSCostCateName.Text, TxtSSubCatName.Text);
               // GrdCostCenter.Rows.Clear();
                if (dt.Rows.Count > 0)
                {
                    //for (int i = 0; i < dt.Rows.Count; i++)
                    //{
                    //    GrdCostCenter.Rows.Add();
                    //    GrdCostCenter.Rows[i].Cells[0].Value = dt.Rows[i]["CostCenterCode"].ToString();
                    //    GrdCostCenter.Rows[i].Cells[1].Value = dt.Rows[i]["CostCenterName"].ToString();
                    //    GrdCostCenter.Rows[i].Cells[2].Value = dt.Rows[i]["CostCategoryName"].ToString();
                    //    GrdCostCenter.Rows[i].Cells[3].Value = dt.Rows[i]["SubCatName"].ToString();
                    //}
                    DataTable selectDtData = new DataTable();
                    GrdCostCenter.AutoGenerateColumns = false;
                    GrdCostCenter.DataSource = selectDtData;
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
        private void Emp()
        {
            try
            {
                if (TxtSCostCenterCode.Text == "Press F1 For Help")
                {
                    TxtSCostCenterCode.Text = "";
                }
                if (TxtSCostCateName.Text == "Press F1 For Help")
                {
                    TxtSCostCateName.Text = "";
                }
                if (TxtSSubCatName.Text == "Press F1 For Help")
                {
                    TxtSSubCatName.Text = "";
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
        private void Emp1()
        {
            try
            {
                if (TxtSCostCenterCode.Text == "")
                {
                    TxtSCostCenterCode.ForeColor = Color.Gray;
                    TxtSCostCenterCode.Text = "Press F1 For Help";
                    this.TxtSCostCenterCode.Leave += new System.EventHandler(this.TxtSCostCenterCode_Leave);
                    this.TxtSCostCenterCode.Enter += new System.EventHandler(this.TxtSCostCenterCode_Enter);

                }
                if (TxtSCostCateName.Text == "")
                {
                    TxtSCostCateName.ForeColor = Color.Gray;
                    TxtSCostCateName.Text = "Press F1 For Help";
                    this.TxtSCostCateName.Leave += new System.EventHandler(this.TxtSCostCateName_Leave);
                    this.TxtSCostCateName.Enter += new System.EventHandler(this.TxtSCostCateName_Enter);

                }
                if (TxtSSubCatName.Text == "")
                {
                    TxtSSubCatName.ForeColor = Color.Gray;
                    TxtSSubCatName.Text = "Press F1 For Help";
                    this.TxtSSubCatName.Leave += new System.EventHandler(this.TxtSSubCatName_Leave);
                    this.TxtSSubCatName.Enter += new System.EventHandler(this.TxtSSubCatName_Enter);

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

        private void BtnProcess1_Click(object sender, EventArgs e)
        {

        }

        private void tabPage2_Click(object sender, EventArgs e)
        {

        }

        private void gridSubCost_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(gridSubCost, gridSubCost.Cols.Count, 13);
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(gridSubCost);
                SW.SWRowHeaderNocomp(gridSubCost);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(gridSubCost);
                SW.SWRowHeaderNocomp(gridSubCost);

            }
            if (gridSubCost.ColSel == 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EmployeeList");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void gridSubCost_Enter(object sender, EventArgs e)
        {
            if (gridSubCost.ColSel == 1)
            {
                lblHelpp.Visible = true;
            }
            //LblRowIns.Visible = true;
            if (gridSubCost.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            LblRowIns.Visible = true;
        }

        private void gridSubCost_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (gridSubCost.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("EmployeeList");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK);
                    }
                }
            }
        }

        private void gridSubCost_Leave(object sender, EventArgs e)
        {

            if (gridSubCost.ColSel == 1)
            {
                gridSubCost.Visible = true;
            }
            LblRowIns.Visible = false;
            if (gridSubCost.Rows.Count > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
        }

        private void gridSubCost_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (gridSubCost.MouseRow != 0 && gridSubCost.MouseCol != 0)
            {
                if (TxtLocationCode.Text != "")
                {
                    if (gridSubCost.ColSel == 1)
                    {
                        Callsearch("EmployeeList");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostCenter");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK);
                }
            }
        }

        private void tbcCostCenter_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (tbcCostCenter.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    gridSubCost.Rows.Count = 1;
                    FillGrid();
                 
                    gridSubCost.Rows.Count = 2;
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }
            

    }
}
