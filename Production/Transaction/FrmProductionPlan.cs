//using System;
//using System.Collections.Generic;
//using System.ComponentModel;
//using System.Data;
//using System.Drawing;
//using System.Linq;
//using System.Text;
//using System.Windows.Forms;
//using System.Data.SqlClient;
//using C1.C1Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmProductionPlan : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable dt = new DataTable();
        public FrmProductionPlan()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            txtPreBy.Text = MdlAuto.StrUserName;
        }

        private void FrmProductionPlan_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                FlexSch.Rows.Count = 1;
                FlexSch.Rows.Count = 2;
                SW.SWRowHeaderNocomp(FlexSch);
                SW.SetFunctionalrights("Production", "Production Planning");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FlxPrdPlan.Rows.Count = 1;
                FlxPrdPlan.Rows.Count = 2;
                TxtYear.Text = Convert.ToString(DateTime.Now.Year);               
                TxtLocationCode.Focus();
                txtPreBy.Text = MdlAuto.StrUserName;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                CmbMonth.Text = "WONO Wise";
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    CodeGen();
                }
                else

                {
                    StrAction = "Update";
                }
                 

                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxPrdPlan))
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
                    SW.SetFunctionalrights("Production", "Production Planning");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlexSch.Rows.Count = 1;
                    FlexSch.Rows.Count = 2;
                    FlxPrdPlan.Rows.Count = 1;
                    FlxPrdPlan.Rows.Count = 2;
                    txtPreBy.Text = MdlAuto.StrUserName;
                    StrAction = "Save";
                    CodeGen();
                    TxtLocationCode.Focus();
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                    string AccYear = MdlAuto.StrAccYear;
                    string[] sps;
                    sps = AccYear.Split("-".ToCharArray());
                    string StartYear = sps[0];
                    string EndYear = sps[1];
                    if (TxtYear.Text != "" && CmbMonth.Text != "")
                    {
                        if (TxtYear.Text == StartYear)
                        {
                            if (CmbMonth.Text != "Apr" && CmbMonth.Text != "May" && CmbMonth.Text != "Jun" && CmbMonth.Text != "Jul" && CmbMonth.Text != "Aug" && CmbMonth.Text != "Sep" && CmbMonth.Text != "Oct" && CmbMonth.Text != "Nov" && CmbMonth.Text != "Dec")
                            {
                                MessageBox.Show("Choose Valid Month");
                                CmbMonth.SelectedIndex = -1;
                            }
                            else
                            {
                                DateTime Dt = DateTime.Now;
                                int Year = Convert.ToInt16(TxtYear.Text.ToString());
                                DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                                TxtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                                DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                                TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                            }
                        }
                        if (TxtYear.Text == EndYear)
                        {
                            if (CmbMonth.Text != "Jan" && CmbMonth.Text != "Feb" && CmbMonth.Text != "Mar")
                            {
                                MessageBox.Show("Choose Valid Month");
                                CmbMonth.Text = "";
                            }
                            else
                            {
                                DateTime Dt = DateTime.Now;
                                int Year = Convert.ToInt16(TxtYear.Text.ToString());
                                DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                                TxtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                                DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                                TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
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

        private void CodeGen()
        {
            txtPreBy.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", SWOT_MFG.MdlAuto.StrUserName); ;
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_ProductionPlanHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtPrdPlanNo.Text = "PP" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtProdPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtAccYear.Text = MdlAuto.StrAccYear;
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Edit":
                        SW.SWComSearch(" Select Distinct a.ProductionPlanNo,a.ProductionPlanDate,b.LocationName from Tbl_ProductionPlanHd a JOIN Tbl_Location b  ON a.LocationCode=b.LocationCode  Where a.AccYear='" + MdlAuto.StrAccYear + "'", "Edit", "a.ProductionPlanNo", "a.ProductionPlanDate", this, "Where", "Production Plan No", "Production Plan Date", "Asc","b.LocationName", "Location Name", "","","", "", "", "", "", "", "", 0, "");
                    break;
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                    case "BatchNo":
                         SW.SWComSearch("select distinct BatchNo,BatchDate,Type from ViwProductionOrders Where BatchNo not in(Select BatchNo From Tbl_ProductionPlanHd)", "BatchNo", "BatchNo", "BatchDate", this, "Where", "Batch No", "Batch Date", "Desc", "Type", "Batch Type", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
                         
                    case "Employee":
                         SW.SWComSearch("Select Distinct a.EmployeeCode,a.EmployeeName From Tbl_EmployeeMaster a", "Employee", "a.EmployeeCode", "a.EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                    case "Employ":
                             SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Employ", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Edit":
                        TxtProdPlanNo.Text = FrmView.listvar;
                        break;
                    case "Employ":
                        txtAppvBy.Text = FrmView.ListSubVar;
                        
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;                    
                        CodeGen();
                         string AccYear = MdlAuto.StrAccYear;
                        string[] sps;
                        sps = AccYear.Split("-".ToCharArray());
                        string StartYear = sps[0];
                        string EndYear = sps[1];
                        if (TxtYear.Text != "" && CmbMonth.Text != "")
                        {
                            if (TxtYear.Text == StartYear)
                            {
                                if (CmbMonth.Text != "Apr" && CmbMonth.Text != "May" && CmbMonth.Text != "Jun" && CmbMonth.Text != "Jul" && CmbMonth.Text != "Aug" && CmbMonth.Text != "Sep" && CmbMonth.Text != "Oct" && CmbMonth.Text != "Nov" && CmbMonth.Text != "Dec")
                                {
                                    MessageBox.Show("Choose Valid Month");
                                    CmbMonth.SelectedIndex = -1;
                                }
                                else
                                {
                                    DateTime Dt = DateTime.Now;
                                    int Year = Convert.ToInt16(TxtYear.Text.ToString());
                                    DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                                    TxtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                                    DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                                    TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                                }
                            }
                            if (TxtYear.Text == EndYear)
                            {
                                if (CmbMonth.Text != "Jan" && CmbMonth.Text != "Feb" && CmbMonth.Text != "Mar")
                                {
                                    MessageBox.Show("Choose Valid Month");
                                    CmbMonth.Text = "";
                                }
                                else
                                {
                                    DateTime Dt = DateTime.Now;
                                    int Year = Convert.ToInt16(TxtYear.Text.ToString());
                                    DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                                    TxtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                                    DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                                    TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                                }
                            }
                        }
                        break;
                    case "Employee":
                        txtPreBy.Text = FrmView.ListSubVar;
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
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectProductionPlan( "","FillGrid",MdlAuto.StrAccYear,"","");
            FlxEPrdPlan.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlxEPrdPlan.Rows.Add();
                    FlxEPrdPlan[y, "PPNo"] = dt.Rows[i]["ProductionPlanNo"].ToString();
                    FlxEPrdPlan[y, "PPDate"] = Convert.ToDateTime(dt.Rows[i]["ProductionPlanDate"]).ToString("dd/MM/yyyy");                 
                    FlxEPrdPlan[y, "Location"] = dt.Rows[i]["LocationName"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxEPrdPlan);
            }
        }

        private void DisplayHtTable(String PPNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectProductionPlan(PPNo, "SelectHt", "","","");
                if (Dt.Rows.Count > 0)
                {
                    TxtProdPlanDate.Text = Convert.ToDateTime(Dt.Rows[0]["ProductionPlanDate"]).ToString("dd/MM/yyyy");
                    TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);                
                    CmbMonth.Text = Dt.Rows[0]["planType"].ToString();
                    txtPreBy.Text = Dt.Rows[0]["Preparedby"].ToString();
                    txtAppvBy.Text = Dt.Rows[0]["Approvedby"].ToString();
                    TxtYear.Text = Dt.Rows[0]["Year"].ToString();
                    if (Convert.ToString(Dt.Rows[0]["FromDate"]) == "")
                    {
                        TxtFromDate.Text = "";
                    }
                    else
                    {
                        TxtFromDate.Text = (Convert.ToDateTime(Dt.Rows[0]["FromDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(Dt.Rows[0]["ToDate"]) == "")
                    {
                        TxtToDate.Text = "";
                    }
                    else
                    {
                        TxtToDate.Text = (Convert.ToDateTime(Dt.Rows[0]["ToDate"]).ToString("dd/MM/yyyy"));
                    }                 
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataRow DRow1 = null;
            DataTable dtdatawono = new DataTable();
            string com = TxtLocationCode.Text + TxtPrdPlanNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ProductionPlanNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScheduleNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlanQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("DepatchDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Priority", typeof(string)));        
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            dtdatawono.Columns.Add(new DataColumn("ProductionPlanNo", typeof(string)));
            dtdatawono.Columns.Add(new DataColumn("PartCode", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("OperationCode", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("MachineNo", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("Norms", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("PlanQty", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("Date", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("Shift1", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("PlanForShift1", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("Shift2", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("PlanForShift2", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("Shift3", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("PlanForShift3", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("TotalPlannedQty", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < FlexSch.Rows.Count - 1; i++)
            {
                if (Convert.ToBoolean(FlexSch[i + 1, 9]) == true)
                {
                    DRow = DtData.NewRow();
                    DRow["ProductionPlanNo"] = Convert.ToString(com);
                    DRow["ScheduleNo"] = Convert.ToString(FlexSch[i + 1, 1]);
                    DRow["WoNo"] = Convert.ToString(FlexSch[i + 1, 2]);
                    DRow["CustomerCode"] = Convert.ToString(FlexSch[i + 1, 3]);
                    DRow["PartNo"] = Convert.ToString(FlexSch[i + 1, 4]);
                    DRow["PlanQty"] = Convert.ToString(FlexSch[i + 1, 5]);
                    DRow["TotalQty"] = Convert.ToString(FlexSch[i + 1, 6]);
                    DRow["DepatchDate"] = Convert.ToString(FlexSch[i + 1, 7]);
                    DRow["Priority"] = Convert.ToString(FlexSch[i + 1, 8]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            for (int i = 0; i < FlxPrdPlan.Rows.Count - 1; i++)
            {

                string s0 = Convert.ToString(FlxPrdPlan[i + 1, 8]);
                string shift;
                if (s0 == "True")
                {
                    shift = "1";
                }
                else
                {
                    shift = "0";
                }

                string s1 = Convert.ToString(FlxPrdPlan[i + 1, 10]);
                string shift2;
                if (s1 == "True")
                {
                    shift2 = "1";
                }
                else
                {
                    shift2 = "0";
                }

                string s2 = Convert.ToString(FlxPrdPlan[i + 1, 12]);
                string shift3;
                if (s2 == "True")
                {
                    shift3 = "1";
                }
                else
                {
                    shift3 = "0";
                }

                DRow1 = dtdatawono.NewRow();
                DRow1["ProductionPlanNo"] = Convert.ToString(com);
                DRow1["PartCode"] = Convert.ToString(FlxPrdPlan[i + 1, 1]);
                DRow1["OperationCode"] = Convert.ToString(FlxPrdPlan[i + 1, 2]);
                DRow1["MachineNo"] = Convert.ToString(FlxPrdPlan[i + 1, 4]);
                DRow1["Norms"] = Convert.ToString(FlxPrdPlan[i + 1, 5]);
                DRow1["PlanQty"] = Convert.ToString(FlxPrdPlan[i + 1, 6]);
                DRow1["Date"] = Convert.ToString(FlxPrdPlan[i + 1, 7]);
                DRow1["Shift1"] = Convert.ToDouble(shift);
                DRow1["PlanForShift1"] = Convert.ToString(FlxPrdPlan[i + 1, 9]);
                DRow1["Shift2"] = Convert.ToDouble(shift2);
                DRow1["PlanForShift2"] = Convert.ToString(FlxPrdPlan[i + 1, 11]);
                DRow1["Shift3"] = Convert.ToDouble(shift3);
                DRow1["PlanForShift3"] = Convert.ToString(FlxPrdPlan[i + 1, 13]);
                DRow1["TotalPlannedQty"] = Convert.ToString(FlxPrdPlan[i + 1, 14]);
                DRow1["SINO"] = Convert.ToInt32(i + 1);
                dtdatawono.Rows.Add(DRow1);
                DtAllocate1 = dtdatawono;
            }          

            dt = BL.ProductionPlan(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtProdPlanDate.Text,
            _intIncNo.ToString(), SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), FlagType, DtAllocate, DtAllocate1, CmbMonth.Text, txtPreBy.Text, txtAppvBy.Text, TxtYear.Text, TxtFromDate.Text, TxtToDate.Text);

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlexSch.Rows.Count = 1;
                FlexSch.Rows.Count = 2;
                SW.SetFunctionalrights("Production", "Production Planning");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                FlxPrdPlan.Rows.Count = 1;
                FlxPrdPlan.Rows.Count = 2;
                CodeGen();
                TxtYear.Text = Convert.ToString(DateTime.Now.Year);             
                TxtLocationCode.Focus();
                txtPreBy.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FrmProductionPlan_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                    FrmV.ShowDialog(this);
                }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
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

        private void DisplayDtTable(String PPNo)
        {
            DataTable DS = new DataTable();
            DS = BL.SelectProductionPlan(PPNo, "SelectDt", "","","");
            FlexSch.Rows.Count = 1;
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    FlexSch.Rows.Add();
                    FlexSch[i + 1, 1] = DS.Rows[i]["ScheduleNo"].ToString();                   
                    FlexSch[i + 1, 2] = DS.Rows[i]["WoNo"].ToString();
                    FlexSch[i + 1, 3] = DS.Rows[i]["CustomerCode"].ToString();
                    FlexSch[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();
                    FlexSch[i + 1, 5] = DS.Rows[i]["PlanQty"].ToString();
                    FlexSch[i + 1, 6] = DS.Rows[i]["TotalQty"].ToString();
                    if (Convert.ToString(DS.Rows[i]["DepatchDate"]) == "")
                    {
                        FlexSch[i + 1, 7] = "";
                    }
                    else
                    {
                        FlexSch[i + 1, 7] = Convert.ToDateTime(DS.Rows[i]["DepatchDate"]).ToString("dd/MM/yyyy");
                    }
                    FlexSch[i + 1, 8] = DS.Rows[i]["Priority"].ToString();                             
                   
                }
                SW.SWRowHeaderNocomp(FlexSch);
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblS1, LblHp, 0);
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHp.Visible = false;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBatchNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("BatchNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBatchNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BatchNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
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

        private void TxtBatchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("BatchNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
         
            {
              
                DataTable DS = new DataTable();
                DS = BL.SelectProductionPlan(CmbMonth.Text, "FillWoNo", MdlAuto.StrAccYear,TxtFromDate.Text,TxtToDate.Text);
                DataTable dtp = new DataTable();
                DataTable dtp1 = new DataTable();
                DataRow Ver = null;
                //dtp.Columns.Add(new DataColumn("LotNo", typeof(string)));
                dtp.Columns.Add(new DataColumn("PartNo", typeof(string)));
                dtp.Columns.Add(new DataColumn("PlanQty", typeof(string)));
                dtp.Columns.Add(new DataColumn("SchNo", typeof(string)));
           
                //dtp.Columns.Add(new DataColumn("ProductionNo", typeof(string)));

                for (int i = 0; i < FlexSch.Rows.Count - 1; i++)
                {
                    if (Convert.ToInt16(FlexSch[i + 1, 9]) == 1)
                    {
                        Ver = dtp.NewRow();
                        // Ver["LotNo"] = Convert.ToString(GrdLensIssue.Rows[i].Cells[0].Value);
                        Ver["PartNo"] = Convert.ToString(FlexSch[i + 1, 4]);
                        Ver["PlanQty"] = Convert.ToString(FlexSch[i + 1, 6]);
                        Ver["SchNo"] = Convert.ToString(FlexSch[i + 1, 1]); 
                        dtp.Rows.Add(Ver);
                        dtp1 = dtp;
                    }
                }

                FlxPrdPlan.Rows.Count=1;
                DataSet Dt = new DataSet();
                Dt = BL.SelectProductionPlanwono("", "WONO Wise", dtp1, "", "", "", "", CmbMonth.Text);
                int Row = Dt.Tables[0].Rows.Count;          
                if (Row > 0)
                {
                    for (int i = 0; i < Row; i++)
                    {

                        FlxPrdPlan.Rows.Add();
                        FlxPrdPlan[i + 1, 1] = Dt.Tables[0].Rows[i]["PartNo"].ToString();
                        FlxPrdPlan[i + 1, 2] = Dt.Tables[0].Rows[i]["OpCode"].ToString();
                        FlxPrdPlan[i + 1, 3] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Dt.Tables[0].Rows[i]["OpCode"].ToString());
                        FlxPrdPlan[i + 1, 4] = Dt.Tables[0].Rows[i]["MachineCode"].ToString();
                        FlxPrdPlan[i + 1, 5] = Dt.Tables[0].Rows[i]["NormperHour"].ToString();
                        FlxPrdPlan[i + 1, 6] = Dt.Tables[0].Rows[i]["PlanQty"].ToString();
                        FlxPrdPlan[i + 1, 7] = Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy");
                        FlxPrdPlan[i + 1, 16] = Dt.Tables[0].Rows[i]["ROW"].ToString();
                      // FlxPrdPlan[i + 1, 17] = Dt.Tables[0].Rows[i]["ROW1"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(FlxPrdPlan);
            }
            Time();
        }   

        public void Time()
        {

            for (int i = 0; i < FlxPrdPlan.Rows.Count - 1; i++)
            {
                double Shift1 = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                double a = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                double mod = Math.Round(a % Shift1);
                double mod1 = Math.Floor(a / Shift1);
                double Y = Convert.ToDouble(SW.SWGet_NameTwo("NoofShift", "Tbl_CapacityPlanDt", "MachineCode", Convert.ToString(FlxPrdPlan[i + 1, 4]), "CapacityMonth", CmbMonth.Text));
                if (Y == 3)
                {
                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 16]) == 1)
                    {

                        if (mod1 == 0)
                        {
                            FlxPrdPlan[i + 1, 9] = mod;
                            FlxPrdPlan[i + 1, 11] = "0";
                            FlxPrdPlan[i + 1, 13] = "0";
                        }
                        if (mod1 == 1)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = mod;
                            FlxPrdPlan[i + 1, 13] = "0";

                        }
                        if (mod1 == 2)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = Shift1;
                            FlxPrdPlan[i + 1, 13] = mod;
                        }
                        if (mod1 >= 3)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = Shift1;
                            FlxPrdPlan[i + 1, 13] = Shift1;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;

                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        {
                            FlxPrdPlan[i + 1, 12] = true;
                            FlxPrdPlan.Cols[12].AllowEditing = false;
                        }
                        FlxPrdPlan[i + 1, 15] = (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) + Convert.ToDouble(FlxPrdPlan[i + 1, 11]) + Convert.ToDouble(FlxPrdPlan[i + 1, 13])));
                    }
                    else
                    {
                        if (Convert.ToDouble(FlxPrdPlan[i, 13]) == 0)
                        {
                            if (Convert.ToDouble(FlxPrdPlan[i, 11]) == 0)
                            {

                                if (Convert.ToDouble(FlxPrdPlan[i, 9]) == 0)                                
                                {
                                    FlxPrdPlan[i + 1, 9] = 0;
                                    FlxPrdPlan[i + 1, 11] = "0";
                                    FlxPrdPlan[i + 1, 13] = "0";                                  

                                }
                                else
                                {
                                    //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                    //{

                                    double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 9]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                    double Hrs = 8 - Qty;
                                    double s = 0;
                                    if (Hrs > 0)
                                    {
                                        s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                    }
                                    else
                                    {
                                        s = 0;
                                    }
                                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                    {

                                        FlxPrdPlan[i + 1, 9] = s;
                                        double z = Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - s;
                                        double ShiftA = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                                        //double ShiftB = Convert.ToDouble(FlxPrdPlan[i - 1, 5]) + Convert.ToDouble(FlxPrdPlan[i + 1, 9]);
                                        double modA = Math.Round(z % ShiftA);
                                        double mod1A = Math.Floor(z / ShiftA);
                                        if (mod1A == 0)
                                        {

                                            FlxPrdPlan[i + 1, 11] = modA;
                                            FlxPrdPlan[i + 1, 13] = "0";
                                        }
                                        if (mod1A == 1)
                                        {
                                            FlxPrdPlan[i + 1, 11] = ShiftA;
                                            FlxPrdPlan[i + 1, 13] = modA;

                                        }
                                        if (mod1A >= 2)
                                        {

                                            FlxPrdPlan[i + 1, 11] = ShiftA;
                                            FlxPrdPlan[i + 1, 13] = ShiftA;
                                        }

                                    }
                                    else
                                    {
                                        FlxPrdPlan[i + 1, 9] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                    }


                                    // }
                                }


                            }
                            else
                            {
                                //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                //{
                                double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 11]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                double Hrs = 8 - Qty;
                                double s = 0;
                                if (Hrs > 0)
                                {
                                    s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                }
                                else
                                {
                                    s = 0;
                                }
                                if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                {

                                    FlxPrdPlan[i + 1, 11] = s;
                                    double z = Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - s;
                                    double ShiftA = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                                    double modA = Math.Round(z % ShiftA);
                                    double mod1A = Math.Floor(z / ShiftA);
                                    if (mod1A == 0)
                                    {

                                        FlxPrdPlan[i + 1, 13] = modA;
                                    }
                                    if (mod1A >= 1)
                                    {

                                        FlxPrdPlan[i + 1, 13] = ShiftA;
                                    }

                                }
                                else
                                {
                                    FlxPrdPlan[i + 1, 11] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                }

                                //}
                            }

                        }
                        else
                        {
                            //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                            //{
                            double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 13]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                            double Hrs = 8 - Qty;
                            double s = 0;
                            if (Hrs > 0)
                            {
                                s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                            }
                            else
                            {
                                s = 0;
                            }
                            if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                            {

                                FlxPrdPlan[i + 1, 13] = s;

                            }
                            else
                            {
                                FlxPrdPlan[i + 1, 13] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                            }

                            //}
                        }

                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        {
                            FlxPrdPlan[i + 1, 12] = true;
                            FlxPrdPlan.Cols[12].AllowEditing = false;
                        }

                    }
                }
                if (Y == 2)
                {
                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 16]) == 1)
                    {

                        if (mod1 == 0)
                        {
                            FlxPrdPlan[i + 1, 9] = mod;
                            FlxPrdPlan[i + 1, 11] = "0";
                           // FlxPrdPlan[i + 1, 13] = "0";
                        }
                        if (mod1 == 1)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = mod;
                          //  FlxPrdPlan[i + 1, 13] = "0";

                        }
                        if (mod1 >= 2)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = Shift1;
                            //FlxPrdPlan[i + 1, 13] = mod;
                        }
                        //if (mod1 >= 3)
                        //{
                        //    FlxPrdPlan[i + 1, 9] = Shift1;
                        //    FlxPrdPlan[i + 1, 11] = Shift1;
                        //    FlxPrdPlan[i + 1, 13] = Shift1;
                        //}
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        //if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        //{
                        //    FlxPrdPlan[i + 1, 12] = true;
                        //    FlxPrdPlan.Cols[12].AllowEditing = false;
                        //}
                        FlxPrdPlan[i + 1, 15] = (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) + Convert.ToDouble(FlxPrdPlan[i + 1, 11])));
                    }
                    else
                    {
                        //if (Convert.ToDouble(FlxPrdPlan[i, 13]) == 0)
                        //{
                            if (Convert.ToDouble(FlxPrdPlan[i, 11]) == 0)
                            {

                                if (Convert.ToDouble(FlxPrdPlan[i, 9]) == 0)
                                {
                                    if (mod1 == 0)
                                    {
                                        FlxPrdPlan[i + 1, 9] = mod;
                                        FlxPrdPlan[i + 1, 11] = "0";
                                       // FlxPrdPlan[i + 1, 13] = "0";
                                    }
                                    if (mod1 == 1)
                                    {
                                        FlxPrdPlan[i + 1, 9] = Shift1;
                                        FlxPrdPlan[i + 1, 11] = mod;
                                       // FlxPrdPlan[i + 1, 13] = "0";

                                    }
                                    if (mod1 >= 2)
                                    {
                                        FlxPrdPlan[i + 1, 9] = Shift1;
                                        FlxPrdPlan[i + 1, 11] = Shift1;
                                       // FlxPrdPlan[i + 1, 13] = mod;
                                    }
                                    //if (mod1 >= 3)
                                    //{
                                    //    FlxPrdPlan[i + 1, 9] = Shift1;
                                    //    FlxPrdPlan[i + 1, 11] = Shift1;
                                    //    FlxPrdPlan[i + 1, 13] = Shift1;
                                    //}

                                }
                                else
                                {
                                    //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                    //{

                                    double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 9]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                    double Hrs = 8 - Qty;
                                    double s = 0;
                                    if (Hrs > 0)
                                    {
                                        s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                    }
                                    else
                                    {
                                        s = 0;
                                    }
                                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                    {

                                        FlxPrdPlan[i + 1, 9] = s;
                                        double z = Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - s;
                                        double ShiftA = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                                        double modA = Math.Round(z % ShiftA);
                                        double mod1A = Math.Floor(z / ShiftA);
                                        if (mod1A == 0)
                                        {

                                            FlxPrdPlan[i + 1, 11] = modA;
                                          //  FlxPrdPlan[i + 1, 13] = "0";
                                        }
                                        if (mod1A >= 1)
                                        {
                                            FlxPrdPlan[i + 1, 11] = ShiftA;
                                           // FlxPrdPlan[i + 1, 13] = modA;

                                        }
                                        //if (mod1A >= 2)
                                        //{

                                        //    FlxPrdPlan[i + 1, 11] = ShiftA;
                                        //    FlxPrdPlan[i + 1, 13] = ShiftA;
                                        //}

                                    }
                                    else
                                    {
                                        FlxPrdPlan[i + 1, 9] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                    }


                                    // }
                                }


                            }
                            else
                            {
                                //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                //{
                                double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 11]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                double Hrs = 8 - Qty;
                                double s = 0;
                                if (Hrs > 0)
                                {
                                    s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                }
                                else
                                {
                                    s = 0;
                                }
                                if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                {

                                    FlxPrdPlan[i + 1, 11] = s;                                   

                                }
                                else
                                {
                                    FlxPrdPlan[i + 1, 11] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                }

                                //}
                            }

                       // }
                        //else
                        //{
                        //    //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                        //    //{
                        //    double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 13]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                        //    double Hrs = 8 - Qty;
                        //    double s = 0;
                        //    if (Hrs > 0)
                        //    {
                        //        s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                        //    }
                        //    else
                        //    {
                        //        s = 0;
                        //    }
                        //    if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                        //    {

                        //        FlxPrdPlan[i + 1, 13] = s;

                        //    }
                        //    else
                        //    {
                        //        FlxPrdPlan[i + 1, 13] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                        //    }

                        //    //}
                        //}

                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        //if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        //{
                        //    FlxPrdPlan[i + 1, 12] = true;
                        //    FlxPrdPlan.Cols[12].AllowEditing = false;
                        //}

                    }
                }

            }
        }

        public void TimeNew()
        {

            for (int i = 0; i < FlxPrdPlan.Rows.Count - 1; i++)
            {
                double Shift1 = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                double a = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                double mod = Math.Round(a % Shift1);
                double mod1 = Math.Floor(a / Shift1);
                double Y = Convert.ToDouble(SW.SWGet_NameTwo("NoofShift", "Tbl_CapacityPlanDt", "MachineCode", Convert.ToString(FlxPrdPlan[i + 1, 4]), "CapacityMonth", CmbMonth.Text));
                if (Y == 3)
                {
                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 16]) == 1)
                    {

                        if (mod1 == 0)
                        {
                            FlxPrdPlan[i + 1, 9] = mod;
                            FlxPrdPlan[i + 1, 11] = "0";
                            FlxPrdPlan[i + 1, 13] = "0";
                        }
                        if (mod1 == 1)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = mod;
                            FlxPrdPlan[i + 1, 13] = "0";

                        }
                        if (mod1 == 2)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = Shift1;
                            FlxPrdPlan[i + 1, 13] = mod;
                        }
                        if (mod1 >= 3)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = Shift1;
                            FlxPrdPlan[i + 1, 13] = Shift1;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;

                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        {
                            FlxPrdPlan[i + 1, 12] = true;
                            FlxPrdPlan.Cols[12].AllowEditing = false;
                        }
                        FlxPrdPlan[i + 1, 15] = (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) + Convert.ToDouble(FlxPrdPlan[i + 1, 11]) + Convert.ToDouble(FlxPrdPlan[i + 1, 13])));
                    }
                    else
                    {
                        if (Convert.ToDouble(FlxPrdPlan[i, 13]) == 0)
                        {
                            if (Convert.ToDouble(FlxPrdPlan[i, 11]) == 0)
                            {

                                if (Convert.ToDouble(FlxPrdPlan[i, 9]) == 0)
                                {
                                    FlxPrdPlan[i + 1, 9] = 0;
                                    FlxPrdPlan[i + 1, 11] = "0";
                                    FlxPrdPlan[i + 1, 13] = "0";

                                }
                                else
                                {
                                    //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                    //{

                                    double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 9]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                    double Hrs = 8 - Qty;
                                    double s = 0;
                                    if (Hrs > 0)
                                    {
                                        s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                    }
                                    else
                                    {
                                        s = 0;
                                    }
                                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                    {

                                        FlxPrdPlan[i + 1, 9] = s;
                                        double z = Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - s;
                                        double ShiftA = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                                        double modA = Math.Round(z % ShiftA);
                                        double mod1A = Math.Floor(z / ShiftA);
                                        if (mod1A == 0)
                                        {

                                            FlxPrdPlan[i + 1, 11] = modA;
                                            FlxPrdPlan[i + 1, 13] = "0";
                                        }
                                        if (mod1A == 1)
                                        {
                                            FlxPrdPlan[i + 1, 11] = ShiftA;
                                            FlxPrdPlan[i + 1, 13] = modA;

                                        }
                                        if (mod1A >= 2)
                                        {

                                            FlxPrdPlan[i + 1, 11] = ShiftA;
                                            FlxPrdPlan[i + 1, 13] = ShiftA;
                                        }

                                    }
                                    else
                                    {
                                        FlxPrdPlan[i + 1, 9] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                    }


                                    // }
                                }


                            }
                            else
                            {
                                //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                //{
                                double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 11]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                double Hrs = 8 - Qty;
                                double s = 0;
                                if (Hrs > 0)
                                {
                                    s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                }
                                else
                                {
                                    s = 0;
                                }
                                if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                {

                                    FlxPrdPlan[i + 1, 11] = s;
                                    double z = Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - s;
                                    double ShiftA = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                                    double modA = Math.Round(z % ShiftA);
                                    double mod1A = Math.Floor(z / ShiftA);
                                    if (mod1A == 0)
                                    {

                                        FlxPrdPlan[i + 1, 13] = modA;
                                    }
                                    if (mod1A >= 1)
                                    {

                                        FlxPrdPlan[i + 1, 13] = ShiftA;
                                    }

                                }
                                else
                                {
                                    FlxPrdPlan[i + 1, 11] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                }

                                //}
                            }

                        }
                        else
                        {
                            //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                            //{
                            double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 13]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                            double Hrs = 8 - Qty;
                            double s = 0;
                            if (Hrs > 0)
                            {
                                s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                            }
                            else
                            {
                                s = 0;
                            }
                            if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                            {

                                FlxPrdPlan[i + 1, 13] = s;

                            }
                            else
                            {
                                FlxPrdPlan[i + 1, 13] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                            }

                            //}
                        }

                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        {
                            FlxPrdPlan[i + 1, 12] = true;
                            FlxPrdPlan.Cols[12].AllowEditing = false;
                        }

                    }
                }
                if (Y == 2)
                {
                    if (Convert.ToDouble(FlxPrdPlan[i + 1, 16]) == 1)
                    {

                        if (mod1 == 0)
                        {
                            FlxPrdPlan[i + 1, 9] = mod;
                            FlxPrdPlan[i + 1, 11] = "0";
                            // FlxPrdPlan[i + 1, 13] = "0";
                        }
                        if (mod1 == 1)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = mod;
                            //  FlxPrdPlan[i + 1, 13] = "0";

                        }
                        if (mod1 >= 2)
                        {
                            FlxPrdPlan[i + 1, 9] = Shift1;
                            FlxPrdPlan[i + 1, 11] = Shift1;
                            //FlxPrdPlan[i + 1, 13] = mod;
                        }
                        //if (mod1 >= 3)
                        //{
                        //    FlxPrdPlan[i + 1, 9] = Shift1;
                        //    FlxPrdPlan[i + 1, 11] = Shift1;
                        //    FlxPrdPlan[i + 1, 13] = Shift1;
                        //}
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        //if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        //{
                        //    FlxPrdPlan[i + 1, 12] = true;
                        //    FlxPrdPlan.Cols[12].AllowEditing = false;
                        //}
                        FlxPrdPlan[i + 1, 15] = (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) + Convert.ToDouble(FlxPrdPlan[i + 1, 11])));
                    }
                    else
                    {
                        //if (Convert.ToDouble(FlxPrdPlan[i, 13]) == 0)
                        //{
                        if (Convert.ToDouble(FlxPrdPlan[i, 11]) == 0)
                        {

                            if (Convert.ToDouble(FlxPrdPlan[i, 9]) == 0)
                            {
                                if (mod1 == 0)
                                {
                                    FlxPrdPlan[i + 1, 9] = mod;
                                    FlxPrdPlan[i + 1, 11] = "0";
                                    // FlxPrdPlan[i + 1, 13] = "0";
                                }
                                if (mod1 == 1)
                                {
                                    FlxPrdPlan[i + 1, 9] = Shift1;
                                    FlxPrdPlan[i + 1, 11] = mod;
                                    // FlxPrdPlan[i + 1, 13] = "0";

                                }
                                if (mod1 >= 2)
                                {
                                    FlxPrdPlan[i + 1, 9] = Shift1;
                                    FlxPrdPlan[i + 1, 11] = Shift1;
                                    // FlxPrdPlan[i + 1, 13] = mod;
                                }
                                //if (mod1 >= 3)
                                //{
                                //    FlxPrdPlan[i + 1, 9] = Shift1;
                                //    FlxPrdPlan[i + 1, 11] = Shift1;
                                //    FlxPrdPlan[i + 1, 13] = Shift1;
                                //}

                            }
                            else
                            {
                                //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                                //{

                                double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 9]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                                double Hrs = 8 - Qty;
                                double s = 0;
                                if (Hrs > 0)
                                {
                                    s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                                }
                                else
                                {
                                    s = 0;
                                }
                                if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                                {

                                    FlxPrdPlan[i + 1, 9] = s;
                                    double z = Convert.ToDouble(FlxPrdPlan[i + 1, 6]) - s;
                                    double ShiftA = Convert.ToDouble(FlxPrdPlan[i + 1, 5]) * 8;
                                    double modA = Math.Round(z % ShiftA);
                                    double mod1A = Math.Floor(z / ShiftA);
                                    if (mod1A == 0)
                                    {

                                        FlxPrdPlan[i + 1, 11] = modA;
                                        //  FlxPrdPlan[i + 1, 13] = "0";
                                    }
                                    if (mod1A >= 1)
                                    {
                                        FlxPrdPlan[i + 1, 11] = ShiftA;
                                        // FlxPrdPlan[i + 1, 13] = modA;

                                    }
                                    //if (mod1A >= 2)
                                    //{

                                    //    FlxPrdPlan[i + 1, 11] = ShiftA;
                                    //    FlxPrdPlan[i + 1, 13] = ShiftA;
                                    //}

                                }
                                else
                                {
                                    FlxPrdPlan[i + 1, 9] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                                }


                                // }
                            }


                        }
                        else
                        {
                            //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                            //{
                            double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 11]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                            double Hrs = 8 - Qty;
                            double s = 0;
                            if (Hrs > 0)
                            {
                                s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                            }
                            else
                            {
                                s = 0;
                            }
                            if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                            {

                                FlxPrdPlan[i + 1, 11] = s;

                            }
                            else
                            {
                                FlxPrdPlan[i + 1, 11] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                            }

                            //}
                        }

                        // }
                        //else
                        //{
                        //    //if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > Shift1)
                        //    //{
                        //    double Qty = Math.Round(Convert.ToDouble(FlxPrdPlan[i, 13]) / Convert.ToDouble(FlxPrdPlan[i, 5]));
                        //    double Hrs = 8 - Qty;
                        //    double s = 0;
                        //    if (Hrs > 0)
                        //    {
                        //        s = Hrs * Convert.ToDouble(FlxPrdPlan[i + 1, 5]);
                        //    }
                        //    else
                        //    {
                        //        s = 0;
                        //    }
                        //    if (Convert.ToDouble(FlxPrdPlan[i + 1, 6]) > s)
                        //    {

                        //        FlxPrdPlan[i + 1, 13] = s;

                        //    }
                        //    else
                        //    {
                        //        FlxPrdPlan[i + 1, 13] = Convert.ToDouble(FlxPrdPlan[i + 1, 6]);
                        //    }

                        //    //}
                        //}

                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 9]) > 0)
                        {
                            FlxPrdPlan[i + 1, 8] = true;
                            FlxPrdPlan.Cols[8].AllowEditing = false;
                        }
                        if (Convert.ToDouble(FlxPrdPlan[i + 1, 11]) > 0)
                        {
                            FlxPrdPlan[i + 1, 10] = true;
                            FlxPrdPlan.Cols[10].AllowEditing = false;
                        }
                        //if (Convert.ToDouble(FlxPrdPlan[i + 1, 13]) > 0)
                        //{
                        //    FlxPrdPlan[i + 1, 12] = true;
                        //    FlxPrdPlan.Cols[12].AllowEditing = false;
                        //}

                    }
                }

            }
        }
     
        private void FlxPrdPlan_EnterCell(object sender, EventArgs e)
        {
          
        }

        private void TbControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbControl.SelectedTab.Text == "Edit")
                {
                    FlxPrdPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Production Planning");
                    StrAction = "Save";
                    FillGrid();
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                }
                else if (TbControl.SelectedTab.Text == "Add")
                {
                    FlxPrdPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    SW.SetFunctionalrights("Production", "Production Planning");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                }
                if (StrAction == "Cancel")
                {
                    FlxPrdPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    SW.SetFunctionalrights("Production", "Production Planning");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxEPrdPlan_Click(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = FlxEPrdPlan.Row;
                if (selectedRow > 0)
                {
                    if (Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]) != "")
                    {
                        if (FlxEPrdPlan.ColSel == 5)
                        {
                            SW.SetFunctionalrights("Production", "Production Planning");
                            StrAction = "Update";
                            TbControl.SelectedTab = Add;
                            TxtLocationName.Text = Convert.ToString(FlxEPrdPlan[selectedRow, "Location"]);
                            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationName", Convert.ToString(FlxEPrdPlan[selectedRow, "Location"]));
                            string sp = Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]);
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtPrdPlanNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            TxtAccYear.Text = sps[1].ToString();
                            DisplayHtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]));
                            DisplayDtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]));
                            DisplayDtTablewono(Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]));
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            TbControl.Focus();
                            FlxEPrdPlan.Col = 1;
                            txtPreBy.Text = MdlAuto.StrUserName;
                        }
                        else if (FlxEPrdPlan.ColSel == 6)
                        {
                            SW.SetFunctionalrights("Production", "Production Planning");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            FlxEPrdPlan.Col = 1;
                            if (SW.ChkReverseData("This Production Planing No", "Tbl_CapcityPlanHd", "ProductionPlanNo", Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]), "", "", "Capacity Plan"))
                            {
                                //if (SW.ChkReverseData("This Production Planing No", "Tbl_SCPOHd", "JobInitiationNo", Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]), "", "", "Subcontrator PO"))
                                //{

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SelectProductionPlan(Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]), "Delete","","","");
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
                                        SW.SWCntrlsClear(this);
                                        FillGrid();
                                        FlxEPrdPlan.Col = 1;
                                        txtPreBy.Text = MdlAuto.StrUserName;
                                    }
                                //}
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
        private void DisplayDtTablewono(String EntryNo)
        {
            DataTable DS = new DataTable();
            DS = BL.SelectProductionPlan(EntryNo, "SelectDtwono", "","","");
            FlxPrdPlan.Rows.Count = 1;
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    FlxPrdPlan.Rows.Add();
                    FlxPrdPlan[i + 1, 1] = DS.Rows[i]["PartCode"].ToString();
                    FlxPrdPlan[i + 1, 2] = DS.Rows[i]["OperationCode"].ToString();
                    FlxPrdPlan[i + 1, 3] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", DS.Rows[i]["OperationCode"].ToString());
                    FlxPrdPlan[i + 1, 4] = DS.Rows[i]["MachineNo"].ToString();
                    FlxPrdPlan[i + 1, 5] = DS.Rows[i]["Norms"].ToString();
                    FlxPrdPlan[i + 1, 6] = DS.Rows[i]["PlanQty"].ToString();                    
                    if (Convert.ToString(DS.Rows[i]["Date"]) == "")
                    {
                        FlxPrdPlan[i + 1, 7] = "";
                    }
                    else
                    {
                        FlxPrdPlan[i + 1, 7] = Convert.ToDateTime(DS.Rows[i]["Date"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(DS.Rows[i]["Shift1"]) == "1")
                    {
                        FlxPrdPlan[i + 1, 8] = true;
                    }
                    else
                    {
                        FlxPrdPlan[i + 1, 8] = false;
                    }
                    FlxPrdPlan[i + 1, 9] = DS.Rows[i]["PlanForShift1"].ToString();                 
                
                    if (Convert.ToString(DS.Rows[i]["Shift2"]) == "1")
                    {
                        FlxPrdPlan[i + 1, 10] = true;
                    }
                    else
                    {
                        FlxPrdPlan[i + 1, 10] = false;
                    }
                    FlxPrdPlan[i + 1, 11] = DS.Rows[i]["PlanForShift2"].ToString();
                    if (Convert.ToString(DS.Rows[i]["Shift3"]) == "1")
                    {
                        FlxPrdPlan[i + 1, 12] = true;
                    }
                    else
                    {
                        FlxPrdPlan[i + 1, 12] = false;
                    }
                    FlxPrdPlan[i + 1, 13] = DS.Rows[i]["PlanForShift3"].ToString();
                    FlxPrdPlan[i + 1, 14] = DS.Rows[i]["TotalPlannedQty"].ToString();   
                }

                SW.SWRowHeaderNocomp(FlxPrdPlan);
            }
            
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtProdPlanNo.Clear();
            FillGrid();
        }

        private void TxtProdPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Edit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Edit");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdPlanNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtProdPlanNo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectProductionPlan(TxtProdPlanNo.Text,"TextChanged","","","");
                    FlxEPrdPlan.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            FlxEPrdPlan.Rows.Add();
                            FlxEPrdPlan[y, "PPNo"] = dt.Rows[i]["ProductionPlanNo"].ToString();
                            FlxEPrdPlan[y, "PPDate"] = Convert.ToDateTime(dt.Rows[i]["ProductionPlanDate"]).ToString("dd/MM/yyyy");                          
                            FlxEPrdPlan[y, "Location"] = dt.Rows[i]["LocationName"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlxEPrdPlan);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void PanelSchedule_Paint(object sender, PaintEventArgs e)
        {

        }

        private void txtPreBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Employee");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtPreBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
        //    {
        //        if (e.KeyCode != Keys.Escape)
        //        {
        //            int keyCode = (int)Keys.F1;
        //            if ((int)e.KeyCode == keyCode)
        //            {
        //                Callsearch("Employee");
        //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
        //                FrmV.ShowDialog(this);
        //            }
        //            else
        //            {
        //                e.SuppressKeyPress = false;
        //                e.Handled = true;
        //            }
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void txtAppvBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employ");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtAppvBy, label2, 1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_Leave(object sender, EventArgs e)
        {
            try
            {
                label2.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Employ");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void txtAppvBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employ");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionPlan");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtFromDate_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFromDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDate_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtFromDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDate.Text);
                        TxtFromDate.Clear();
                        TxtFromDate.Focus();
                    }
                    else if (TxtFromDate.Text != "")
                    {
                        if (TxtToDate.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                            {
                                TxtFromDate.Text = "";
                                TxtFromDate.Focus();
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDate.Text != "")
                {
                    if (TxtToDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDate.Text), Convert.ToDateTime(TxtFromDate.Text), "To Date") == false)
                        {
                            TxtFromDate.Text = "";
                            TxtFromDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtToDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDate_Leave(object sender, EventArgs e)
        {
            try
            {
              
                if (TxtToDate.Text != "")
                {
                    if (TxtToDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDate.Text);
                        TxtToDate.Clear();
                        TxtToDate.Focus();
                    }
                    else if (TxtToDate.Text != "")
                    {
                        if (TxtFromDate.Text != "")
                        {
                            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                            {
                                TxtToDate.Text = "";
                                TxtToDate.Focus();
                            }
                            //else if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtProdPlanDate.Text), Convert.ToDateTime(TxtToDate.Text), "Plan Date") == false)
                            //{
                            //    TxtToDate.Text = "";
                            //    TxtToDate.Focus();
                            //}
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtToDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                FlexSch.Rows.Count=1;
                DataTable DS = new DataTable();
                DS = BL.SelectProductionPlan(CmbMonth.Text, "FillWoNo", MdlAuto.StrAccYear, Convert.ToDateTime(TxtFromDate.Text).ToString("yyyy/MM/dd"), Convert.ToDateTime(TxtToDate.Text).ToString("yyyy/MM/dd"));
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexSch.Rows.Add();
                        FlexSch[i + 1, 1] = DS.Rows[i]["MonthSchNo"].ToString();
                        FlexSch[i + 1, 2] = DS.Rows[i]["WoNo"].ToString();
                        FlexSch[i + 1, 3] = DS.Rows[i]["CustomerCode"].ToString();
                        FlexSch[i + 1, 4] = DS.Rows[i]["PartCode"].ToString();
                        FlexSch[i + 1, 5] = Convert.ToDouble(DS.Rows[i]["Qty"]).ToString();
                        FlexSch[i + 1, 6] = Convert.ToDouble(DS.Rows[i]["Qty"]).ToString();
                        FlexSch[i + 1, 7] = Convert.ToDateTime(DS.Rows[i]["DespatchDate"]).ToString("dd/MM/yyyy");
                        FlexSch[i + 1, 8] = "";
                   
                    }
                }
                SW.SWRowHeaderNocomp(FlexSch);
            }
        }

        private void CmbMonth_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }
        }

        private void CmbMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private string checkdate()
        {

            string sMonth = CmbMonth.Text;
            string MonthNo = "";
            switch (sMonth)
            {
                case "Jan":
                    MonthNo = "01";
                    break;
                case "Feb":
                    MonthNo = "02";
                    break;
                case "Mar":
                    MonthNo = "03";
                    break;
                case "Apr":
                    MonthNo = "04";
                    break;
                case "May":
                    MonthNo = "05";
                    break;
                case "Jun":
                    MonthNo = "06";
                    break;
                case "Jul":
                    MonthNo = "07";
                    break;
                case "Aug":
                    MonthNo = "08";
                    break;
                case "Sep":
                    MonthNo = "09";
                    break;
                case "Oct":
                    MonthNo = "10";
                    break;
                case "Nov":
                    MonthNo = "11";
                    break;
                case "Dec":
                    MonthNo = "12";
                    break;
            }
            return MonthNo;

        }
        private void CmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                string AccYear = MdlAuto.StrAccYear;
                string[] sps;
                sps = AccYear.Split("-".ToCharArray());
                string StartYear = sps[0];
                string EndYear = sps[1];
                if (TxtYear.Text != "" && CmbMonth.Text != "")
                {
                    if (TxtYear.Text == StartYear)
                    {
                        if (CmbMonth.Text != "Apr" && CmbMonth.Text != "May" && CmbMonth.Text != "Jun" && CmbMonth.Text != "Jul" && CmbMonth.Text != "Aug" && CmbMonth.Text != "Sep" && CmbMonth.Text != "Oct" && CmbMonth.Text != "Nov" && CmbMonth.Text != "Dec")
                        {
                            MessageBox.Show("Choose Valid Month");
                            CmbMonth.SelectedIndex = -1;
                        }
                        else
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYear.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            TxtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                        }
                    }
                    if (TxtYear.Text == EndYear)
                    {
                        if (CmbMonth.Text != "Jan" && CmbMonth.Text != "Feb" && CmbMonth.Text != "Mar")
                        {
                            MessageBox.Show("Choose Valid Month");
                            CmbMonth.Text = "";
                        }
                        else
                        {
                            DateTime Dt = DateTime.Now;
                            int Year = Convert.ToInt16(TxtYear.Text.ToString());
                            DateTime startOfMonth = new DateTime(Year, Int32.Parse(checkdate()), 1);
                            TxtFromDate.Text = Convert.ToDateTime(startOfMonth).ToString("dd/MM/yyyy");
                            DateTime endOfMonth = new DateTime(Year, Int32.Parse(checkdate()), DateTime.DaysInMonth(Year, Int32.Parse(checkdate())));
                            TxtToDate.Text = Convert.ToDateTime(endOfMonth).ToString("dd/MM/yyyy");
                        }
                    }
                }
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDate.Text != "")
                {
                    if (TxtFromDate.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFromDate.Text), Convert.ToDateTime(TxtToDate.Text), "From Date") == false)
                        {
                            TxtToDate.Text = "";
                            TxtToDate.Focus();
                        }
                        //else if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtPlanDate.Text), Convert.ToDateTime(TxtToDate.Text), "Plan Date") == false)
                        //{
                        //    TxtToDate.Text = "";
                        //    TxtToDate.Focus();
                        //}
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            //if (CmbExport.Text == "Excel")
            //{
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {

                    FlxPrdPlan.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);

                }
           // }
        }

        private void FlxPrdPlan_Click(object sender, EventArgs e)
        {

        }
    }
}
