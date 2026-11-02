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
    public partial class FrmMachineCapacityPlan : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable dt = new DataTable();
        public FrmMachineCapacityPlan()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmCapacityPlan_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                FlxCapcityPlan.Rows.Count = 2;
                SW.SWRowHeaderNocomp(FlxCapcityPlan);
                SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                
                TxtLocationCode.Focus();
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
                    if (SW.SWFlxGridValidate(FlxCapcityPlan))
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
                    SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlxCapcityPlan.Rows.Count = 1;
                    FlxCapcityPlan.Rows.Count = 2;
                    StrAction = "Save";
                    CodeGen();
                    LoadBatch();
                    TxtLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_CapcityPlanHd", "IncNo", "LocationCode", "AccYear", MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtCapPlanNo.Text = "CP" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtCapPlanDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                        SW.SWComSearch("  Select Distinct a.CapacityPlanNo,a.CapacityPlanDate,b.LocationName,c.BatchNo,a.Linename  from Tbl_CapcityPlanHd a JOIN Tbl_Location b ON a.LocationCode=b.LocationCode JOIN Tbl_CapacityPlanDt c ON a.CapacityPlanNo=c.CapacityPlanNo Where  len(c.BatchNo) in (select max(len( BatchNo)) from Tbl_CapacityPlanDt where  CapacityPlanNo=a.CapacityPlanNo) and a.AccYear='" + MdlAuto.StrAccYear + "'", "Edit", "a.CapacityPlanNo", "a.CapacityPlanDate", this, "Where", "Capacity Plan No", "Capacity Plan Date", "Asc", "b.LocationName", "Location Name", "c.BatchNo", "Batch No", "a.Linename", "Line name", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Line":
                    //    SW.SWComSearch("Select Distinct ProductionArea from Tbl_ProductionPlanDt Where ProductionArea<>''", "Line", "ProductionArea", "", this, "Where", "Production Area", "", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Line":
                        String StrSql1 = "select Distinct WCCode,wcname from  Tbl_WorkCenterMaster where WCCode in (select distinct cell from  viewpndplanvscapcity where MMSNo='" + TxtPrdPlanNo.Text + "')";
                        SW.SWComSearch(StrSql1, "Line", "WCCode", "wcname", this, "where", "Production Code", "Production Area", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case"Machine":

                        SW.SWComSearch("Select Distinct MachineCode,MachineName from ViwMachines", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
        
                        break;
                    case "employee":
                        SW.SWComSearch("Select Distinct a.EmployeeCode,a.EmployeeName From Tbl_EmployeeMaster a", "employee", "a.EmployeeCode", "a.EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select Distinct ProductionPlanNo ,ProductionPlanDate  from Tbl_ProductionPlanhd ", "Planno", "ProductionPlanNo", "ProductionPlanDate", this, "", "ProductionPlan No", "ProductionPlan Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Planno":
                      //  SW.SWComSearch("  Select Distinct ProductionPlanNo,ProductionPlanDate, STUFF((SELECT ',' + US.wono FROM TmpPlanno US WHERE US.Planno = ProductionPlanNo  order by us.wono FOR XML PATH('')), 1, 1, '') as BatchNo from Tbl_ProductionPlanHd    where ProductionPlanNo in (select ProductionPlanNo from viewpndplanvscapcity )       ", "Planno", "ProductionPlanNo", "ProductionPlanDate", this, "where", "ProductionPlan No", "ProductionPlan Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct a.MMSNo,a.MMSDate,b.WoNo from tbl_mmsstockhd a, tbl_mmsstockdt b where a.MMSNo = b.MMSNo  and b.RemoveItem=0 and a.AccYear = '" + MdlAuto.StrAccYear + "' and a.MMSNo in (select MMSNo from viewpndplanvscapcity )", "Planno", "a.MMSNo", "a.MMSDate", this, "where", "MMMS No", "MMS Date", "Desc", "b.WoNo", "WoNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void LoadBatch()
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectCapacityPlan("", "BatchProcess", "", Dt);
            FlxGrdBatch.Rows.Count = 1;
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    FlxGrdBatch.Rows.Add();
                    FlxGrdBatch[i + 1, "BatchNo"] = Dt.Rows[i]["BatchNo"].ToString();
                }
                SW.SWRowHeaderNoComp(FlxGrdBatch);
            }
        }

        public void ShowRecords(FrmView Frm)
        {
            try
            {
                switch (MdlAuto.Tmpfield)
                {
                    case "Edit":
                        TxtCapacityPlanNo.Text = FrmView.listvar;
                        break;

                    case "Line":
                        TxtLine.Text = FrmView.listvar;
                        txtlinename.Text = FrmView.ListSubVar;
                        break;

                    case "Planno":
                        TxtPrdPlanNo .Text = FrmView.listvar;
                        TxtProdPlanDate.Text = FrmView.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                        CodeGen();
                        break;
                    case "Machine":
                        int SelR = FlxCapcityPlan.Row;
                        if (SW.SWFlexGridCheckReapted(FlxCapcityPlan, FrmView.listvar, 1))
                        {
                            FlxCapcityPlan[SelR, "MachineCode"] = FrmView.listvar;
                            FlxCapcityPlan[SelR, "MachineName"] = FrmView.ListSubVar;
                        }
                        else
                        {
                            MessageBox.Show("Machine Code  Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "employee":

                        int SelectRow1 = c1FlexGrid1.Row;
                        if (SW.SWFlexGridCheckReapted(c1FlexGrid1,FrmView.listvar,1))
                        {
                            c1FlexGrid1[SelectRow1, "EmployeeCode"] = FrmView.listvar;
                            c1FlexGrid1[SelectRow1, "EmployeeName"] = FrmView.ListSubVar;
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

        private void DisplayHtTable(String CPNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectCapacityPlan(CPNo, "SelectHt", "", Dt);
                if (Dt.Rows.Count > 0)
                {
                    TxtCapPlanDate.Text = Convert.ToDateTime(Dt.Rows[0]["CapacityPlanDate"]).ToString("dd/MM/yyyy");
                    TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    CmbMonth.Text = Dt.Rows[0]["Month"].ToString();
                    TxtYear.Text = Dt.Rows[0]["Year"].ToString();
                    TxtTotHours.Text = Dt.Rows[0]["TotalPlanHrs"].ToString();
                    TxtLine.Text = Dt.Rows[0]["Line"].ToString();
                    txtlinename.Text = Dt.Rows[0]["Linename"].ToString();
                    txtmanper.Text = Dt.Rows[0]["manper"].ToString();
                    TxtPrdPlanNo.Text = Dt.Rows[0]["ProductionPlanNo"].ToString();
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
            string com = TxtCapPlanNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CapacityPlanNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("Machinename", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoMacHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoofShift", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoofDays", typeof(string)));
            DtData.Columns.Add(new DataColumn("WDmachHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoofmachHrsSunday", typeof(string)));
            DtData.Columns.Add(new DataColumn("noofSunday", typeof(string)));
            DtData.Columns.Add(new DataColumn("SDmachHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("Othrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalHrsMonth", typeof(string)));
            DtData.Columns.Add(new DataColumn("NetHrsMonth", typeof(string)));
            //DtData.Columns.Add(new DataColumn("CycleTime", typeof(string)));
            //DtData.Columns.Add(new DataColumn("RunTime", typeof(string)));
            //DtData.Columns.Add(new DataColumn("SettingTime", typeof(string)));
            //DtData.Columns.Add(new DataColumn("TotalHour", typeof(string)));
            //DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            //DtData.Columns.Add(new DataColumn("MainPartNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("ProductionArea", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("Efficientfactor", typeof(string)));
            DtData.Columns.Add(new DataColumn("CapacityMonth", typeof(string)));

            for (int i = 0; i < FlxCapcityPlan.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxCapcityPlan[i + 1, "Machinecode"]) != "" )
                {
                    DRow = DtData.NewRow();
                    DRow["CapacityPlanNo"] = Convert.ToString(com);
                    DRow["MachineCode"] = Convert.ToString(FlxCapcityPlan[i + 1, "machinecode"]);
                    DRow["Machinename"] = Convert.ToString(FlxCapcityPlan[i + 1, "machineName"]);
                    DRow["NoMacHrs"] = Convert.ToString(FlxCapcityPlan[i + 1, "NoMacHrs"]);
                    DRow["NoofShift"] = Convert.ToString(FlxCapcityPlan[i + 1, "noofShift"]);
                    DRow["NoofDays"] = Convert.ToString(FlxCapcityPlan[i + 1, "NoofDays"]);
                    DRow["WDmachHrs"] = Convert.ToString(FlxCapcityPlan[i + 1, "WDmachHrs"]);
                    DRow["NoofmachHrsSunday"] = Convert.ToString(FlxCapcityPlan[i + 1, "NoofmachHrsSunday"]);
                    DRow["noofSunday"] = Convert.ToString(FlxCapcityPlan[i + 1, "Noofsunday"]);
                    DRow["SDmachHrs"] = Convert.ToString(FlxCapcityPlan[i + 1, "SDmachHrs"]);
                    DRow["Othrs"] = Convert.ToString(FlxCapcityPlan[i + 1, "Othrs"]);
                    DRow["TotalHrsMonth"] = Convert.ToString(FlxCapcityPlan[i + 1, "TotalHrsMonth"]);
                    DRow["NetHrsMonth"] = Convert.ToString(FlxCapcityPlan[i + 1, "NetHrsMonth"]);
                    //DRow["CycleTime"] = Convert.ToString(FlxCapcityPlan[i + 1, "CycleTime"]);
                    //DRow["RunTime"] = Convert.ToString(FlxCapcityPlan[i + 1, "RunTime"]);
                    //DRow["SettingTime"] = Convert.ToString(FlxCapcityPlan[i + 1, "SettingTime"]);
                    //DRow["TotalHour"] = Convert.ToString(FlxCapcityPlan[i + 1, "TotalHour"]);
                    //DRow["Remarks"] = Convert.ToString(FlxCapcityPlan[i + 1, "Remarks"]);
                    //DRow["MainPartNo"] = Convert.ToString(FlxCapcityPlan[i + 1, "MainPartNo"]);
                    //DRow["ProductionArea"] = Convert.ToString(FlxCapcityPlan[i + 1, "ProductionArea"]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DRow["Efficientfactor"] = Convert.ToString(FlxCapcityPlan[i + 1, "Efficientfactor"]);
                    DRow["CapacityMonth"] = CmbMonth.Text;
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("CapacityPlanNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("BatchNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));

            //for (int j = 0; j < FlxGrdBatch.Rows.Count - 1; j++)
            //{
            //    DRow1 = DtData1.NewRow();
            //    DRow1["CapacityPlanNo"] = Convert.ToString(com);
            //    DRow1["BatchNo"] = Convert.ToString(FlxCapcityPlan[j + 1, "BatchNo"]);
            //    DRow1["SINO"] = Convert.ToInt32(j + 1);
            //    DtData1.Rows.Add(DRow1);
            //    DtAllocate1 = DtData1;
            //}

            dt = BL.CapacityPlan(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtCapPlanDate.Text,_intIncNo.ToString(), MdlAuto.StrUserName,
                SW.SWDateNow().ToString(), FlagType, DtAllocate, CmbMonth.Text, TxtYear.Text, TxtLine.Text, TxtTotHours.Text, DtAllocate1,TxtPrdPlanNo.Text ,txtlinename.Text,txtmanper.Text );

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxCapcityPlan.Rows.Count = 1;
                FlxCapcityPlan.Rows.Count = 2;
                SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FrmCapacityPlan_FormClosing(object sender, FormClosingEventArgs e)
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
                    FrmView FrmV = new FrmView(this, "CapacityPlan");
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
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHp.Visible = false;
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblS1, LblHp, 0);
            }
        }

        private void DisplayDtTable(String CPNo)
        {
            try
            {
                FlxCapcityPlan.Rows.Count = 1;
                DataTable Dt = new DataTable();
                Dt = BL.SelectCapacityPlan(CPNo, "SelectDt", "", Dt);
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    FlxCapcityPlan.Rows.Count = 1;
                    for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                    {
                        FlxCapcityPlan.Rows.Add();

         

                        FlxCapcityPlan[y, "machinecode"] = Dt.Rows[i]["machinecode"].ToString();
                        FlxCapcityPlan[y, "machineName"] = Dt.Rows[i]["machineName"].ToString();
                        FlxCapcityPlan[y, "NoMacHrs"] = Dt.Rows[i]["NoMacHrs"].ToString();
                        FlxCapcityPlan[y, "noofShift"] = Dt.Rows[i]["noofShift"].ToString();
                        FlxCapcityPlan[y, "NoofDays"] = Dt.Rows[i]["NoofDays"].ToString();
                        FlxCapcityPlan[y, "WDmachHrs"] = Dt.Rows[i]["WDmachHrs"].ToString();
                        FlxCapcityPlan[y, "NoofmachHrsSunday"] = Dt.Rows[i]["NoofmachHrsSunday"].ToString();
                        FlxCapcityPlan[y, "Noofsunday"] = Dt.Rows[i]["Noofsunday"].ToString();
                        FlxCapcityPlan[y, "SDmachHrs"] = Dt.Rows[i]["SDmachHrs"].ToString();
                        FlxCapcityPlan[y, "Othrs"] = Dt.Rows[i]["Othrs"].ToString();
                        FlxCapcityPlan[y, "TotalHrsMonth"] = Dt.Rows[i]["TotalHrsMonth"].ToString();
                        FlxCapcityPlan[y, "NetHrsMonth"] = Dt.Rows[i]["NetHrsMonth"].ToString();
                        FlxCapcityPlan[y, "Efficientfactor"] = Dt.Rows[i]["Efficientfactor"].ToString();
                        FlxCapcityPlan[y, "CapacityMonth"] = Dt.Rows[i]["CapacityMonth"].ToString();
                       
                    }
                    SW.SWRowHeaderNocomp(FlxCapcityPlan);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayBatchDtTable(String CPNo)
        {
            try
            {
                FlxGrdBatch.Rows.Count = 1;
                DataTable Dt = new DataTable();
                Dt = BL.SelectCapacityPlan(CPNo, "SelectBatchDt", "", Dt);
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    FlxGrdBatch.Rows.Count = 1;
                    for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                    {
                        FlxGrdBatch.Rows.Add();
                        FlxGrdBatch[y, "BatchNo"] = Dt.Rows[i]["BatchNo"].ToString();
                        FlxGrdBatch[y, "Select"] = true;
                    }
                    SW.SWRowHeaderNocomp(FlxGrdBatch);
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
            dt = BL.SelectCapacityPlan("", "FillGrid", MdlAuto.StrAccYear, dt);
            FlxEPrdPlan.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlxEPrdPlan.Rows.Add();
                    FlxEPrdPlan[y, "CPNo"] = dt.Rows[i]["CapacityPlanNo"].ToString();
                    FlxEPrdPlan[y, "CPDate"] = Convert.ToDateTime(dt.Rows[i]["CapacityPlanDate"]).ToString("dd/MM/yyyy");
                    FlxEPrdPlan[y, "BatchNo"] = dt.Rows[i]["BatchNo"].ToString();
                    FlxEPrdPlan[y, "Linename"] = dt.Rows[i]["Linename"].ToString();
                    FlxEPrdPlan[y, "Location"] = dt.Rows[i]["LocationName"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxEPrdPlan);
            }
        }

        private void Process()
        {
            double Hour = 0.00, TotHour = 0.00;
            DataRow DRow = null;
            DataTable DtData = new DataTable();
            DtData.Columns.Add(new DataColumn("BatchNo", typeof(string)));
            ////for (int i = 0; i < FlxGrdBatch.Rows.Count - 1; i++)
            ////{
            ////    DRow = DtData.NewRow();
            ////    DRow["BatchNo"] = Convert.ToString(FlxGrdBatch[i + 1, "BatchNo"]);
            ////    DtData.Rows.Add(DRow);
            ////}
            DataTable Dt1 = new DataTable();
            if (TxtLine.Text != "")
            {
                Dt1 = BL.SelectCapacityPlan(TxtLine.Text, "LoadPlan", TxtPrdPlanNo.Text , DtData);
            }
            else
            {
                //Dt1 = BL.SelectCapacityPlan("", "LoadPlanLine", "", DtData);
            }
            if (Dt1.Rows.Count > 0)
            {
                FlxCapcityPlan.Rows.Count = 1;
                for (int i = 0; i < Dt1.Rows.Count; i++)
                {
                    int PartCount = 0;
                    FlxCapcityPlan.Rows.Add();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "WoNo"] = Dt1.Rows[i]["WoNo"].ToString();
                    
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "PartNo"] = Dt1.Rows[i]["ItemCode"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "PartName"] = Dt1.Rows[i]["ItemName"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "MainPartNo"] = Dt1.Rows[i]["MainPartNo"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "BatchNo"] = TxtPrdPlanNo.Text;
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RollingLength"] = "0.00";
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "Length"] = "0.00";
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "width"] ="0.00";
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "thick"] ="0.00";
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "weight"] = "0.00";
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RMType"] = Dt1.Rows[i]["RMTypeCode"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "Length"] = Dt1.Rows[i]["length"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "width"] = Dt1.Rows[i]["width"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "thick"] = Dt1.Rows[i]["Thickness"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "weight"] = Dt1.Rows[i]["UnitWeight"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RMType"] = Dt1.Rows[i]["RMTypeCode"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "ProductionArea"] = SW.SWGet_Name("wcname", "Tbl_WorkCenterMaster", "WCCode", TxtLine.Text);

                   // FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "ProductionArea"] = Dt1.Rows[i]["ProductionArea"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "TotalQty"] = Dt1.Rows[i]["Qty"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "ActualQty"] = Dt1.Rows[i]["Qty"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "CycleTime"] = Dt1.Rows[i]["CycleTime"].ToString();
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RunTime"] = SW.STRndFormatNo((Convert.ToDouble(Dt1.Rows[i]["Qty"]) * Convert.ToDouble(Dt1.Rows[i]["CycleTime"])) / 60, 2);
                    for (int k = 0; k < FlxCapcityPlan.Rows.Count - 1; k++)
                    {
                        if (Convert.ToString(FlxCapcityPlan[k + 1, "PartName"]).Contains(Dt1.Rows[i]["ItemName"].ToString()) == true)
                        {
                            PartCount = PartCount + 1;
                        }
                    }
                    if (PartCount > 1)
                    {
                        FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "SettingTime"] = Dt1.Rows[i]["MinorSetting"].ToString();
                    }
                    else
                    {
                        FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "SettingTime"] = Dt1.Rows[i]["MajorSetting"].ToString();
                    }
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "TotalHour"] = SW.STRndFormatNo((Convert.ToDouble(FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RunTime"]) + Convert.ToDouble(FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "SettingTime"])) / 60, 2);
                    FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "Select"] = true;
                    //Hour = SW.STRndFormatNo((Convert.ToDouble(FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RunTime"]) + Convert.ToDouble(FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "SettingTime"])) / 60, 2);
                   // TotHour = TotHour + Hour;

                     int hours = (Convert.ToInt32(FlxCapcityPlan[i + 1, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[i + 1, "SettingTime"]))/60;
                                int minutes = (Convert.ToInt32(FlxCapcityPlan[i + 1, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[i + 1, "SettingTime"])) % 60;
 
                                 var time = string.Format("{0} : {1}", hours, minutes);
                                 FlxCapcityPlan[i + 1, "TotalHour"] = (Convert.ToInt32(FlxCapcityPlan[i + 1, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[i + 1, "SettingTime"]));

                                 Hour = (Convert.ToInt32(FlxCapcityPlan[i + 1, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[i + 1, "SettingTime"])); 
                                TotHour = TotHour + Hour;
                            }
                        
                        int tothours = Convert.ToInt32(TotHour) / 60;
                        int totminutes = Convert.ToInt32(TotHour) % 60;
                        var tottime = string.Format("{0} : {1}", tothours, totminutes);
                        TxtTotHours.Text = tottime;
                
               // TxtTotHours.Text = TotHour.ToString();

                DataRow DRowProcess;
                DataTable DtProcess = new DataTable();
                DataTable Dt5 = new DataTable();
                DtProcess.Columns.Add(new DataColumn("CapacityPlanNo", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("BatchNo", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("ProductionArea", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("ActualQty", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("TotalHour", typeof(string)));
                DtProcess.Columns.Add(new DataColumn("SlNo", typeof(int)));

                DtProcess.Rows.Clear();
                for (int y = 1; y <= FlxCapcityPlan.Rows.Count - 1; y++)
                {
                    if (Convert.ToBoolean(FlxCapcityPlan[y, "Select"]) == true)
                    {
                        DRowProcess = DtProcess.NewRow();
                        DRowProcess["CapacityPlanNo"] = TxtLocationCode.Text + TxtCapPlanNo.Text + "/" + TxtAccYear.Text; ;
                        DRowProcess["PartNo"] = Convert.ToString(FlxCapcityPlan[y, "PartNo"]);
                        DRowProcess["PartName"] = Convert.ToString(FlxCapcityPlan[y, "PartName"]);
                        DRowProcess["BatchNo"] = Convert.ToString(FlxCapcityPlan[y, "BatchNo"]);
                        FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "RollingLength"] = "0.00";   
                        DRowProcess["ProductionArea"] = Convert.ToString(FlxCapcityPlan[y, "ProductionArea"]);
                        DRowProcess["ActualQty"] = Convert.ToDouble(FlxCapcityPlan[y, "ActualQty"]);
                        DRowProcess["TotalHour"] = Convert.ToDouble(FlxCapcityPlan[y, "TotalHour"]);
                        DRowProcess["SlNo"] = Convert.ToInt32(y + 1);
                        DtProcess.Rows.Add(DRowProcess);
                    }
                }
                Dt5 = BL.SelectCapacityProcess(DtProcess);
                if (Dt5.Rows.Count > 0)
                {
                    FlxCapcityPlan.Rows.Add();
                    for (int k = 0; k < Dt5.Rows.Count; k++)
                    {
                        FlxCapcityPlan.Rows.Add();
                        CellStyle cs1 = FlxCapcityPlan.Styles.Add("First");
                        cs1.Font = new Font(FlxCapcityPlan.Font, FontStyle.Bold);
                        FlxCapcityPlan.Rows[FlxCapcityPlan.Rows.Count - 1].Style = cs1;
                        FlxCapcityPlan.Rows[FlxCapcityPlan.Rows.Count - 1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "ProductionArea"] = Dt5.Rows[k]["ProductionArea"].ToString();
                        FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "ActualQty"] = Dt5.Rows[k]["ActualQty"].ToString();
                        FlxCapcityPlan[FlxCapcityPlan.Rows.Count - 1, "TotalHour"] = Dt5.Rows[k]["TotalHour"].ToString();
                    }
                }
                SW.SWRowHeaderNoComp(FlxCapcityPlan);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                //int Count = 0;
                //int RowCount = FlxGrdBatch.Rows.Count;
                //int j = 0, i = 0;
                //while (j < RowCount - 1)
                //{
                //    if (Convert.ToBoolean(FlxGrdBatch[j + 1, "Select"]) != true)
                //    {
                //        Count = Count + 1;
                //        j = j + 1;
                //    }
                //    else
                //    {
                //        j = j + 1;
                //    }
                //}
                //if (RowCount != Count + 1)
                //{
                //    while (i < RowCount - 1)
                //    {
                //        if (Convert.ToBoolean(FlxGrdBatch[i + 1, "Select"]) != true)
                //        {
                //            FlxGrdBatch.Rows.Remove(FlxGrdBatch.Rows[i + 1]);
                //            RowCount = FlxGrdBatch.Rows.Count;
                //            SW.SWRowHeaderNocomp(FlxGrdBatch);
                //        }
                //        else
                //        {
                //            i = i + 1;
                //        }
                //    }
                //}
                //else
                //{
                //    MessageBox.Show("Please Select Any One Batch...", SW.strCompanyName,MessageBoxButtons.OK,MessageBoxIcon.Information);
                //    FlxGrdBatch.Col = 2;
                //    return;
                //}
                Process();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLine_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Line");
            //        FrmView FrmV = new FrmView(this, "CapacityPlan");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLine_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Line");
            //           FrmView FrmV = new FrmView(this, "CapacityPlan");
            //            FrmV.ShowDialog(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLine_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //        {
            //            Callsearch("Line");
            //            FrmView FrmV = new FrmView(this, "CapacityPlan");
            //            FrmV.ShowDialog(this);
            //            e.Handled = true;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLine_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtLine_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void CalculateTotHours()
        {
            int SelectRow = FlxCapcityPlan.Row;
            if (Convert.ToString(FlxCapcityPlan[SelectRow, "PartNo"]) != "")
            {
                for (int i = 0; i < FlxCapcityPlan.Rows.Count - 1; i++)
                {
                    if (Convert.ToBoolean(FlxCapcityPlan[i + 1, "Select"]) == true)
                    {

                    }
                }
            }
        }

        private void RemoveEmptyRows()
        {
            int Count = 0;
            int RowCount = FlxCapcityPlan.Rows.Count;
            int j = 0, i = 0;
            while (j < RowCount - 1)
            {
                if (Convert.ToString(FlxCapcityPlan[j + 1, "PartNo"]) == "")
                {
                    Count = Count + 1;
                    j = j + 1;
                }
                else
                {
                    j = j + 1;
                }
            }
            if (RowCount != Count + 1)
            {
                while (i < RowCount - 1)
                {
                    if (Convert.ToString(FlxCapcityPlan[i + 1, "PartNo"]) =="")
                    {
                        FlxCapcityPlan.Rows.Remove(FlxCapcityPlan.Rows[i + 1]);
                        RowCount = FlxCapcityPlan.Rows.Count;
                        SW.SWRowHeaderNocomp(FlxCapcityPlan);
                    }
                    else
                    {
                        i = i + 1;
                    }
                }
            }
        }

        private void FlxCapcityPlan_EnterCell(object sender, EventArgs e)
        {
            try
            {
                int SelectRow = FlxCapcityPlan.Row;

                double Hour = 0.00, TotHour = 0.00;
                if (SelectRow > 0)
                {

                    //for (int i = 0; i < FlxCapcityPlan.Rows.Count - 1; i++)
                    //{
                    //if (Convert.ToString(FlxCapcityPlan[i + 1, "PartNo"]) != "")
                    //{



                    //FlxCapcityPlan[y, "machinecode"] = Dt.Rows[i]["machinecode"].ToString();
                    //FlxCapcityPlan[y, "machineName"] = Dt.Rows[i]["machineName"].ToString();
                    //FlxCapcityPlan[y, "NoMacHrs"] = Dt.Rows[i]["NoMacHrs"].ToString();
                    //FlxCapcityPlan[y, "noofShift"] = Dt.Rows[i]["noofShift"].ToString();
                    //FlxCapcityPlan[y, "NoofDays"] = Dt.Rows[i]["NoofDays"].ToString();
                    //FlxCapcityPlan[y, "WDmachHrs"] = Dt.Rows[i]["WDmachHrs"].ToString();
                    //FlxCapcityPlan[y, "NoofmachHrsSunday"] = Dt.Rows[i]["NoofmachHrsSunday"].ToString();
                    //FlxCapcityPlan[y, "Noofsunday"] = Dt.Rows[i]["Noofsunday"].ToString();
                    //FlxCapcityPlan[y, "SDmachHrs"] = Dt.Rows[i]["SDmachHrs"].ToString();
                    //FlxCapcityPlan[y, "Othrs"] = Dt.Rows[i]["Othrs"].ToString();
                    //FlxCapcityPlan[y, "TotalHrsMonth"] = Dt.Rows[i]["TotalHrsMonth"].ToString();
                    //FlxCapcityPlan[y, "NetHrsMonth"] = Dt.Rows[i]["NetHrsMonth"].ToString();


                    Double SDmachHrs = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "SDmachHrs"]);
                    Double WDmachHrs = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "WDmachHrs"]);
                    Double Nomachrs = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "NoMacHrs"]);
                    Double noofShift = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "noofShift"]);
                    Double NoofDays = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "NoofDays"]);
                    Double Noofsunday = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "Noofsunday"]);
                    Double Othrs = Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "Othrs"]);

                    if (TxtLine.Text == "") TxtLine.Text = "0.00";


                    Double Leave;
                    Leave = Convert.ToDouble(TxtLine.Text);

                    Double NOWorkingDays = (NoofDays - (Noofsunday + Leave));

                    if (Convert.ToInt32(Nomachrs) > 0)
                    {
                        FlxCapcityPlan[FlxCapcityPlan.RowSel, "TotalHrsMonth"] = ((Nomachrs * noofShift) * NOWorkingDays) + (NOWorkingDays * Othrs);
                        FlxCapcityPlan[FlxCapcityPlan.RowSel, "WDmachHrs"] = ((Nomachrs * noofShift) * NOWorkingDays);

                        if (Convert.ToInt32(txtlinename.Text) > 0 && txtlinename.Text != "")
                        {
                            FlxCapcityPlan[FlxCapcityPlan.RowSel, "NetHrsMonth"] = (Convert.ToDouble(FlxCapcityPlan[FlxCapcityPlan.RowSel, "TotalHrsMonth"]) * Convert.ToDouble(txtlinename.Text)) / 100;
                        }
                        //int hours = (Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "SettingTime"])) / 60;
                        //int minutes = (Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[FlxCapcityPlan.RowSel, "SettingTime"])) % 60;

                        //var time = string.Format("{0} : {1}", hours, minutes);
                        //FlxCapcityPlan[i + 1, "TotalHour"] = (Convert.ToInt32(FlxCapcityPlan[i + 1, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[i + 1, "SettingTime"]));

                        //Hour = (Convert.ToInt32(FlxCapcityPlan[i + 1, "RunTime"]) + Convert.ToInt32(FlxCapcityPlan[i + 1, "SettingTime"]));
                        //TotHour = TotHour + Hour;

                    }

                    int tothours = Convert.ToInt32(TotHour) / 60;
                    int totminutes = Convert.ToInt32(TotHour) % 60;
                    var tottime = string.Format("{0} : {1}", tothours, totminutes);



                }
            }



            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbControl.SelectedTab.Text == "Edit")
                {
                    FlxCapcityPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                    StrAction = "Save";
                    FillGrid();
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else if (TbControl.SelectedTab.Text == "Add")
                {
                    FlxCapcityPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
                if (StrAction == "Cancel")
                {
                    FlxCapcityPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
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
                    if (Convert.ToString(FlxEPrdPlan[selectedRow, "CPNo"]) != "")
                    {
                        if (FlxEPrdPlan.ColSel == 7)
                        {
                            SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                            StrAction = "Update";
                            TbControl.SelectedTab = Add;
                            string sp = Convert.ToString(FlxEPrdPlan[selectedRow, "CPNo"]);
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtCapPlanNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            TxtAccYear.Text = sps[1].ToString();
                            DisplayHtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "CPNo"]));
                            DisplayDtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "CPNo"]));
                           // DisplayBatchDtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "CPNo"]));
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            TbControl.Focus();
                            FlxEPrdPlan.Col = 1;
                        }
                        else if (FlxEPrdPlan.ColSel == 8)
                        {
                            SW.SetFunctionalrights("Production", "Machine Capacity Planning");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            FlxEPrdPlan.Col = 1;
                          
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.SelectCapacityPlan(Convert.ToString(FlxEPrdPlan[selectedRow, "CPNo"]), "Delete", "", DeleteDtData);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtCapacityPlanNo.Clear();
            FillGrid();
        }

      
        private void TxtCapacityPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Edit");
                FrmView FrmV = new FrmView(this, "CapacityPlan");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCapacityPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Edit");
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void TxtCapacityPlanNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtCapacityPlanNo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectCapacityPlan(TxtCapacityPlanNo.Text, "TextChanged", "", dt);
                    FlxEPrdPlan.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            FlxEPrdPlan.Rows.Add();
                            FlxEPrdPlan[y, "CPNo"] = dt.Rows[i]["CapacityPlanNo"].ToString();
                            FlxEPrdPlan[y, "CPDate"] = Convert.ToDateTime(dt.Rows[i]["CapacityPlanDate"]).ToString("dd/MM/yyyy");
                            FlxEPrdPlan[y, "BatchNo"] = dt.Rows[i]["BatchNo"].ToString();
                            FlxEPrdPlan[y, "Linename"] = dt.Rows[i]["Linename"].ToString();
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

        private void FlxCapcityPlan_Click(object sender, EventArgs e)
        {
            //int SelectRow=FlxCapcityPlan.Row;
            //if (FlxCapcityPlan.ColSel == 7)
            //{
            //    if (Convert.ToString(FlxCapcityPlan[SelectRow, "PartNo"]) == "")
            //    {
            //        FlxCapcityPlan.Cols[7].AllowEditing = false;
            //    }
            //    else
            //    {
            //        FlxCapcityPlan.Cols[7].AllowEditing = true;
            //    }
            //}
        }

        

        
 
        

        

        private void TxtPrdPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Planno");
                    FrmView FrmV = new FrmView(this, "CapacityPlan");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrdPlanNo_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtPrdPlanNo_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtPrdPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Planno");
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void TxtPrdPlanNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Planno");
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void c1FlexGrid1_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (c1FlexGrid1.ColSel == 1)
                    {
                        Callsearch("employee");
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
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
                  
                 //   SW.SWFlexLastColRowGen(c1FlexGrid1, 0, 12);
                }
                if ((int)e.KeyCode == keyCode)
                {

                    if (c1FlexGrid1.ColSel == 1)
                        {
                            Callsearch("employee");
                            FrmView FrmV = new FrmView(this, "CapacityPlan");
                            FrmV.ShowDialog(this);
                            e.SuppressKeyPress = false;
                        }
                     
                  
                }
                else if (e.KeyCode == Keys.F2)
                {
 
                    SW.C1RowDelete( c1FlexGrid1);

                 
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
                     
                        if (c1FlexGrid1.ColSel  == 1)
                        {
                            e.Handled = true;
                            Callsearch("employee");
                            FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void txtmanper_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(txtmanper.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtmanper_Validating(object sender, CancelEventArgs e)
        {
            //Int16 rowno = Convert.ToInt16(txtmanper.Text);
            //for (int i = 0; i < rowno; i++)
            //{
            //    c1FlexGrid1.Rows.Add();
               
            //}
        }

        private void FlxCapcityPlan_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (FlxCapcityPlan.ColSel == 1)
                {
                    Callsearch("Machine");
                    FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void FlxCapcityPlan_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {

                    if (FlxCapcityPlan.ColSel == 1)
                    {
                        e.Handled = true;
                        Callsearch("Machine");
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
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

        private void FlxCapcityPlan_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;

                    SW.SWFlexLastColRowGen(FlxCapcityPlan, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {

                    if (FlxCapcityPlan.ColSel == 1)
                    {
                        Callsearch("Machine");
                        FrmView FrmV = new FrmView(this, "CapacityPlan");
                        FrmV.ShowDialog(this);
                        e.SuppressKeyPress = false;
                    }


                }
                else if (e.KeyCode == Keys.F2)
                {

                    SW.C1RowDelete(FlxCapcityPlan);


                }
                else if (e.KeyCode == Keys.F3)
                {

                    SW.C1RowInsert(FlxCapcityPlan);

                }

                SW.SWRowHeaderNoComp(FlxCapcityPlan);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_Leave(object sender, EventArgs e)
        {
            FillMachine();
        }

       private void    FillMachine()

    {
        try
        {
            FlxCapcityPlan.Rows.Count = 1;
            DataTable Dt = new DataTable();
            Dt = BL.SelectCapacityPlan(Convert.ToString (CmbMonth.SelectedIndex + 1) , "Machine", TxtYear.Text , Dt);
            int row = Dt.Rows.Count;
            if (Dt.Rows.Count > 0)
            {
                FlxCapcityPlan.Rows.Count = 1;
                for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                {
                    FlxCapcityPlan.Rows.Add();

                    FlxCapcityPlan[y, "machinecode"] = Dt.Rows[i]["machinecode"].ToString();
                    FlxCapcityPlan[y, "machineName"] = Dt.Rows[i]["machineName"].ToString();                    
                    FlxCapcityPlan[y, "NoofDays"] = Dt.Rows[i]["Mondays"].ToString();                    
                    FlxCapcityPlan[y, "Noofsunday"] = Dt.Rows[i]["Sundays"].ToString();
                   
                   
                }
                SW.SWRowHeaderNocomp(FlxCapcityPlan);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message.ToString());
        }
    }

       private void CmbMonth_Validated(object sender, EventArgs e)
       {
           if (StrAction != "Update" && FlxCapcityPlan.Rows.Count<3)
           {
           FillMachine();
           }
       }

       private void txtlinename_KeyPress(object sender, KeyPressEventArgs e)
       {
           SW.SWNumeric(txtlinename.Text, e);
       }

    }
}
