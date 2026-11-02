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
    public partial class FrmAppValueWise : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, TmpInc;
        DataTable dtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
    
        DataRow DRow1;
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

        public FrmAppValueWise()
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
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "employee":
                        SW.SWComSearch("Select Distinct a.EmployeeCode,a.EmployeeName From Tbl_EmployeeMaster a", "employee", "a.EmployeeCode", "a.EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select Distinct ProductionPlanNo ,ProductionPlanDate  from Tbl_ProductionPlanhd ", "Planno", "ProductionPlanNo", "ProductionPlanDate", this, "", "ProductionPlan No", "ProductionPlan Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "employee1":
                        SW.SWComSearch("Select Distinct a.EmployeeCode,a.EmployeeName From Tbl_EmployeeMaster a where a.EmployeeCode <>'" + TxtinnEmpcode.Text + "' ", "employee1", "a.EmployeeCode", "a.EmployeeName", this, "Where", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select Distinct ProductionPlanNo ,ProductionPlanDate  from Tbl_ProductionPlanhd ", "Planno", "ProductionPlanNo", "ProductionPlanDate", this, "", "ProductionPlan No", "ProductionPlan Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct ItemCode,ItemName from Tbl_ItemHd  where SubGroup='TE' and ItemCode not in(Select Distinct ItemCode from Tbl_Gauge)", "Part", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable dt = new DataTable();
            FlxGrdApprSetup.Rows.Count = 1;
            dt = BL.SelectAppSetup("", "FillGrid",0);
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdApprSetup.Rows.Add();
                    FlxGrdApprSetup[i + 1, 1] = dt.Rows[i]["ID"].ToString();
                    FlxGrdApprSetup[i + 1, 2] = dt.Rows[i]["displayValue"].ToString();
                    FlxGrdApprSetup[i + 1, 3] = dt.Rows[i]["noOfLevel"].ToString();          

                }
            }
            SW.SWRowHeaderNocomp(FlxGrdApprSetup);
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
                    case "employee":

                        int SelectRow1 = c1FlexGrid1.Row;
                        if (SW.SWFlexGridCheckReapted(c1FlexGrid1, FrmView.listvar, 2))
                        {
                            c1FlexGrid1[SelectRow1, "EmployeeCode"] = FrmView.listvar;
                            c1FlexGrid1[SelectRow1, "EmployeeName"] = FrmView.ListSubVar;
                            
                        }
                        else
                        {
                            MessageBox.Show("Employee Code  Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "employee1":

                        int SelectRow2 = GrdInnerData.Row;
                        if (SW.SWFlexGridCheckReapted(GrdInnerData, FrmView.listvar, 2))
                        {
                            GrdInnerData[SelectRow2, 1] = FrmView.listvar;
                            GrdInnerData[SelectRow2, 2] = FrmView.ListSubVar;

                        }
                        else
                        {
                            MessageBox.Show("Employee Code  Already Exists", SW.strCompanyName);
                        }
                        break;


                }
            }
            catch (Exception ex)
            {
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


        private void DisplayHtTable(String RevisionNo,String Type)
        {
            DataTable Dt = new DataTable();
            
        }

        private void DisplayDtTable(String RevisionNo,String Type)
        {
            try
            {
                //FlxGrdPriceMaster.Rows.Count = 1;
                //DataTable Dt = new DataTable();
                //Dt = BL.SelectPrice(RevisionNo, "SelectDt", Type);
                //int row = Dt.Rows.Count;
                //if (Dt.Rows.Count > 0)
                //{
                //    for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                //    {
                //        FlxGrdPriceMaster.Rows.Add();
                //        FlxGrdPriceMaster[y, "RMCode"] = Dt.Rows[i]["RMCode"].ToString();
                //        FlxGrdPriceMaster[y, "RMName"] = Dt.Rows[i]["RMName"].ToString();
                //        FlxGrdPriceMaster[y, "Price"] = Dt.Rows[i]["Price"].ToString();
                //        FlxGrdPriceMaster[y, "SurfaceArea"] = Dt.Rows[i]["SurfaceArea"].ToString();
                //    }
                //    SW.SWRowHeaderNocomp(FlxGrdPriceMaster);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(String Type)
        {            
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LevelNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Empcode", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmpName", typeof(String)));
            DtData.Columns.Add(new DataColumn("FromN", typeof(String)));
            DtData.Columns.Add(new DataColumn("ToN", typeof(String)));      
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0, y = 1; i < c1FlexGrid1.Rows.Count - 1; i++, y++)
            {
                DRow = DtData.NewRow();
                DRow["LevelNo"] = c1FlexGrid1[y, "Level"];
                DRow["Empcode"] = c1FlexGrid1[y, "EmployeeCode"];
                DRow["EmpName"] = c1FlexGrid1[y, "EmployeeName"];
                DRow["FromN"] = c1FlexGrid1[y, "From"];
                DRow["ToN"] = c1FlexGrid1[y, "To"];     
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            char  Appreq;
            if (AppreqY.Checked)
                Appreq = 'Y';
            else
                Appreq = 'N';
            char  AppType;
            if (AppreqE.Checked)
                AppType = 'E';
            else
                AppType = 'D';

            DtAllocate1 = DtData1;

            dtInsert = BL.ApprovedSetnew(TxtLocationCode.Text, CmbDOCType.SelectedValue.ToString(), Appreq, AppType, TxtNo.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), DtAllocate, DtAllocate1);

            StrErrorResult = BL.checkErrorinDatatable(dtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
               
                SW.SWCntrlsClear(this);
                c1FlexGrid1.Rows.Count = 1;
                SW.SetFunctionalrights("Admin", "Approval Value Wise");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");              

            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }


        private void TbControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbControl.SelectedTab.Text == "Edit")
                {
                 //   FlxGrdPriceMaster.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                   // FillGrid();
                    SW.SetFunctionalrights("Admin", "Approval Value Wise");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                     //   FlxGrdPriceMaster.Rows.Count = 1;
                      //  SW.SWRowHeaderNocomp(FlxGrdPriceMaster);
                        SW.SWCntrlsClear(this);
                      //  GroupCosting.Visible = false;
                      //  GroupRMValues.Visible = true;
                      //  CmbCategory.Enabled = true;
                        CmbDOCType.Enabled = true;
                        SW.SetFunctionalrights("Admin", "Approval Value Wise");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FillGrid();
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

        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                if (SW.ChkRepeatData("ApprovalSetup", "DocType", CmbDOCType.SelectedValue.ToString()))
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(c1FlexGrid1))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.SWNumeric(TxtNo.Text, e);
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedSetup");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedSetup");
                        FrmV.ShowDialog(this);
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

        private void FrmApprodSetup_Load(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            c1FlexGrid1.Rows.Count = 2;
            c1FlexGrid1[c1FlexGrid1.Rows.Count - 1, "From"] = "0";
            DataTable MainPart = new DataTable();
            // 1001 is C011_ParamDetails - C010_ParamId
            MainPart = BL.SelectAppSetup("", "Load", 1001);
            AppreqY.Checked = true;
            AppreqE.Checked = true;
            if (MainPart.Rows.Count > 0)
            {
                CmbDOCType.DataSource = MainPart;
               // CmbDOCType.DisplayMember = "displayValue";
                CmbDOCType.ValueMember = "paramDtlID";
                CmbDOCType.DisplayMember = "displayValue";
                
            }
            FillGrid();

            DtData1.Columns.Add("Level", typeof(String));
            DtData1.Columns.Add("PrimaryEmpCode", typeof(String));
            DtData1.Columns.Add("EmpCode", typeof(String));
            DtData1.Columns.Add("EmpName", typeof(String));          
            DtData1.Columns.Add("SINO", typeof(int));
         
        }

        private void c1FlexGrid1_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (c1FlexGrid1.ColSel == 4)
                {
                    Callsearch("employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedvalueSetup");
                    FrmV.ShowDialog(this);
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void c1FlexGrid1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(c1FlexGrid1, c1FlexGrid1.Cols.Count, 13);
                      double from = 0;
                      for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
                      {
                          if (c1FlexGrid1.Rows.Count > 0)
                          {
                              c1FlexGrid1[i + 1, "Level"] = i + 1;
                              c1FlexGrid1[i + 1, "From"] = from;
                              if (c1FlexGrid1[i + 1, "From"] != null)
                              {
                                  from = Convert.ToDouble(c1FlexGrid1[i + 1, "To"]) + 1;
                              }
                          }
                      }
                      SW.SWRowHeaderNocomp(c1FlexGrid1);
                }
                if ((int)e.KeyCode == keyCode)
                {

                    if (c1FlexGrid1.ColSel == 4)
                    {
                        Callsearch("employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedvalueSetup");
                        FrmV.ShowDialog(this);
                        e.SuppressKeyPress = false;
                    }

                }
                else if (e.KeyCode == Keys.F2)
                {

                    SW.C1RowDelete(c1FlexGrid1);                 

                }
                else if (e.KeyCode == Keys.F3)
                {
                    
                    SW.C1RowInsert(c1FlexGrid1);

                }

                SW.SWRowHeaderNoComp(c1FlexGrid1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void c1FlexGrid1_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {

                    if (c1FlexGrid1.ColSel == 4)
                    {
                        e.Handled = true;
                        Callsearch("employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedvalueSetup");
                        FrmV.ShowDialog(this);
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

        private void TxtNo_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Int16 rowno = Convert.ToInt16(TxtNo.Text);
                for (int i = 0; i < rowno; i++)
                {
                    c1FlexGrid1.Rows.Add();

                }
            }
        }

        private void TxtNo_Validating(object sender, CancelEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Int16 rowno = Convert.ToInt16(TxtNo.Text);
                c1FlexGrid1.Rows.Count = 1;
                for (int i = 0; i < rowno; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i + 1, "LevelNo"] = i + 1;
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Admin", "Approval Value Wise");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                c1FlexGrid1.Rows.Count = 1;
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                CmbDOCType.SelectedIndex = 0;
                AppreqY.Checked = true;
                AppreqN.Checked = false;
                AppreqE.Checked = true;
                AppreqD.Checked = false;
                TxtNo.Text = "";
            }
        }
        public void DisplayDtinnerTable(int ID)
        {
            DtData1 = BL.SelectAppSetup("", "SelectDt1", ID);

        }
        
        public void DisplayDtTable(int ID)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectAppSetup("", "SelectDt", ID);
                int row = dt.Rows.Count;
                c1FlexGrid1.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        c1FlexGrid1.Rows.Add();
                        c1FlexGrid1[i + 1, 1] = dt.Rows[i]["levelSequence"].ToString();
                        c1FlexGrid1[i + 1, 2] = dt.Rows[i]["FromValue"].ToString();
                        c1FlexGrid1[i + 1, 3] = dt.Rows[i]["Tovalue"].ToString();
                        c1FlexGrid1[i + 1, 4] = dt.Rows[i]["approverID"].ToString();
                        c1FlexGrid1[i + 1, 5] = dt.Rows[i]["EmployeeName"].ToString();
                        c1FlexGrid1[i + 1, 6] = "Click";
                    }
                }
             
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void check()
        {
            try
            {
                double from = 0;
                for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
                {
                    if (c1FlexGrid1.Rows.Count > 0)
                    {
                        c1FlexGrid1[i + 1, "Level"] = i + 1;
                        c1FlexGrid1[i + 1, "From"] = from;
                        if (c1FlexGrid1[i + 1, "From"] != null)
                        {
                            from = Convert.ToDouble(c1FlexGrid1[i + 1, "To"]) + 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        public void DisplayHeaderTable(int ID)
        {
            try
            {
                DataTable DT = BL.SelectAppSetup("","SelectHd",ID);
                if (DT.Rows.Count > 0)
                {

                    CmbDOCType.Text = DT.Rows[0]["displayValue"].ToString();
                    if (Convert.ToString(DT.Rows[0]["isAppRequired"]).ToString() == "Y")
                    {
                        AppreqY.Checked = true;
                    }
                    else
                    {
                        AppreqY.Checked = false;
                    }
                    if (Convert.ToString(DT.Rows[0]["isAppRequired"]).ToString() == "N")
                    {
                        AppreqN.Checked = true;
                    }
                    else
                    {
                        AppreqN.Checked = false;
                    }
                    if (Convert.ToString(DT.Rows[0]["appSetUp"]).ToString() == "E")
                    {
                        AppreqE.Checked = true;
                    }
                    else
                    {
                        AppreqE.Checked = false;
                    }
                    if (Convert.ToString(DT.Rows[0]["appSetUp"]).ToString() == "D")
                    {
                        AppreqD.Checked = true;
                    }
                    else
                    {
                        AppreqD.Checked = false;
                    }
                    TxtNo.Text = DT.Rows[0]["noOfLevel"].ToString();
                   
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxGrdApprSetup_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlxGrdApprSetup.MouseRow > 0)
                {
                    int CurrentRow = FlxGrdApprSetup.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FlxGrdApprSetup[CurrentRow, 1]) != "" || Convert.ToString(FlxGrdApprSetup[CurrentRow, 1]) != null)
                        {
                            if (FlxGrdApprSetup.ColSel == 4)
                            {
                                SW.SetFunctionalrights("Admin", "Approval Value Wise");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                int sp = Convert.ToInt32(FlxGrdApprSetup[CurrentRow, 1]);
                                //string[] sps;
                                //sps = sp.Split("/".ToCharArray());
                                //TxtSchNo.Text = Convert.ToString(FlxGrdApprSetup[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtinnerTable(sp);
                               // DisplayInner("SelectInner", sp);
                                TbControl.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                TbControl.Focus();
                                FlxGrdApprSetup.Col = 1;
                            }                  
                            
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void c1FlexGrid1_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            check();
        }

        private void c1FlexGrid1_Click(object sender, EventArgs e)
        {
            int CurrentRow = c1FlexGrid1.Row;
            c1FlexGrid1[CurrentRow, 6] = "Click";
            int selectedRow = c1FlexGrid1.Row;
            if (c1FlexGrid1[selectedRow, 4] != null)
            {
                if (c1FlexGrid1.ColSel == 6)
                {
                    PnlAlternate.Visible = true;
                    PnlAlternate.BringToFront();
                    c1FlexGrid1.Visible = false ;

                    TxtInnLevel.Text = Convert.ToString(c1FlexGrid1[selectedRow, 1]);
                    TxtinnEmpcode.Text = Convert.ToString(c1FlexGrid1[selectedRow, 4]);
                    TxtInnEmpName.Text = Convert.ToString(c1FlexGrid1[selectedRow, 5]);
                    if (Convert.ToString(c1FlexGrid1[selectedRow, 4]) != "")
                    {
                        if (c1FlexGrid1.ColSel == 6)
                        {
                            if (DtData1.Rows.Count >= 1)
                            {
                                FillInnerGrid(DtData1, "DtData1");
                            }
                            c1FlexGrid1.Focus();
                        }
                    }
                }
            }
        }
        private void FillInnerGrid(DataTable DataTab, String st)
        {
            int selectedRow = c1FlexGrid1.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(c1FlexGrid1[selectedRow, 2])))
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdInnerData.Rows.Count = 1;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData1.Rows[inti]["Level"].ToString() == TxtInnLevel.Text) & (DtData1.Rows[inti]["PrimaryEmpCode"].ToString() == TxtinnEmpcode.Text))
                        {
                            GrdInnerData.Rows.Add();
                            GrdInnerData[intr + 1, 1] = DataTab.Rows[inti]["EmpCode"].ToString();
                            GrdInnerData[intr + 1, 2] = DataTab.Rows[inti]["EmpName"].ToString();                         
                            intr += 1;
                        }
                    }
                }
            }
        }
        private void BtnInOk_Click(object sender, EventArgs e)
        {
            int selectedRow = c1FlexGrid1.Row;
            InnerDataDel(DtData1);
            for (int i = 1; i < GrdInnerData.Rows.Count; i++)
            {

                // int selectedRow = GrdflxSCPO.Row;

                //String com = TxtLocCode.Text + TxtPurOrdNo.Text + "/" + TxtAccYear.Text;
                DRow1 = DtData1.NewRow();
                DRow1["Level"] = Convert.ToString(c1FlexGrid1[selectedRow, 1]);
                DRow1["PrimaryEmpCode"] = Convert.ToString(c1FlexGrid1[selectedRow, 4]);
                DRow1["EmpCode"] = Convert.ToString(GrdInnerData[i, 1]);
                DRow1["EmpName"] = Convert.ToString(GrdInnerData[i, 2]);         
                DRow1["SINO"] = Convert.ToInt32(i + 1);               
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
            PnlAlternate.Visible = false;
            PnlAlternate.SendToBack();
            c1FlexGrid1.Visible = true;
        }

        private void BtnIncancel_Click(object sender, EventArgs e)
        {
            PnlAlternate.Visible = false;
            PnlAlternate.SendToBack();
            c1FlexGrid1.Visible = true;
        }

        private void InnerDataDel(DataTable DT1)
        {
            int selectedRow = c1FlexGrid1.Row;
            
            int j = 0;
            j = DT1.Rows.Count;

            if ((j > 0))
            {
                while ((j > 0))
                {
                    string Level = Convert.ToString(c1FlexGrid1[selectedRow, 1]);
                    String PEmpCode = Convert.ToString(c1FlexGrid1[selectedRow, 4]);
                    //string PoNo = Convert.ToString(GrdflxSCPO[selectedRow, 1]);
                    if ((DtData1.Rows[j - 1]["Level"].ToString() == Level && DtData1.Rows[j - 1]["PrimaryEmpCode"].ToString() == PEmpCode))
                    {
                        DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                    }
                    j -= 1;
                }
            }
        }

        private void GrdInnerData_DoubleClick(object sender, EventArgs e)
        {
            if (GrdInnerData.ColSel == 1)
            {

                Callsearch("employee1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedvalueSetup");
                FrmV.ShowDialog(this);

            }
        }

        private void GrdInnerData_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdInnerData, GrdInnerData.Cols.Count, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdInnerData.ColSel == 1)
                {
                    Callsearch("employee1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedvalueSetup");
                    FrmV.ShowDialog(this);
                }
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(GrdInnerData);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdInnerData);
            }
        }

        private void GrdInnerData_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                    if (GrdInnerData.ColSel == 1)
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            Callsearch("employee1");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ApprovedvalueSetup");
                            FrmV.ShowDialog(this);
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


    }
}
