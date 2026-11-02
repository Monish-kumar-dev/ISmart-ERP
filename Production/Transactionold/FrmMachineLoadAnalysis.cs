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
    public partial class FrmMachineLoadAnalysis : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable dt = new DataTable();
        public FrmMachineLoadAnalysis()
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
                FlxPrdPlan.Rows.Count = 1;
                FlxPrdPlan.Rows.Count = 2;
                SW.SWRowHeaderNocomp(FlxPrdPlan);
                SW.SetFunctionalrights("Production", "Machine Load Analysis");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                txtPreBy.Text = MdlAuto.StrUserName;
              
                //DataTable MainPart = new DataTable();
                //MainPart = BL.SelectProductionPlan("", "BatchNo", "");
                //FlxGrdBatch.Rows.Count = 1;
                //if (MainPart.Rows.Count > 0)
                //{
                //    for (int k = 0; k < MainPart.Rows.Count; k++)
                //    {
                //        FlxGrdBatch.Rows.Add();
                //        FlxGrdBatch[k + 1, "WONo"] = MainPart.Rows[k]["BatchNo"].ToString();
              
                //    }
                //    SW.SWRowHeaderNoComp(FlxGrdBatch);
                //}
                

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
                    SW.SetFunctionalrights("Production", "Machine Load Analysis");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlxPrdPlan.Rows.Count = 1;
                    FlxPrdPlan.Rows.Count = 2;
                    StrAction = "Save";
                    CodeGen();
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
            txtPreBy.Text = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName); ;
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    _intIncNo = SW.SWGetMaxCode("Tbl_MachineloadPlanHd", "IncNo", "LocationCode", "AccYear", MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtPrdPlanNo.Text =  Convert.ToString(String.Format("{0:D5}", _intIncNo));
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
                        SW.SWComSearch("Select Distinct a.LoadPlanNo,a.LoadPlanDate,b.LocationCode ,b.LocationName from Tbl_MachineloadPlanHd  a JOIN Tbl_Location b  ON a.LocationCode=b.LocationCode Where a.AccYear='" + MdlAuto.StrAccYear + "'", "Edit", "a.LoadPlanNo", "a.LoadPlanDate", this, "Where", "Production Plan No", "Production Plan Date", "Asc", "b.LocationCode", "Location Code No", "b.LocationName", "Location Name", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(FrmView Frm)
        {
            try
            {
                switch (MdlAuto.Tmpfield)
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
                       // TxtYear.Text = Convert.ToString(DateTime.Now.Year);
                        CodeGen();
                        break;

                    case "BatchNo":
                        txtPreBy.Text = FrmView.ListSubVar;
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
            dt = BL.SelectMachineloadPlan("","", "FillGrid", MdlAuto.StrAccYear);
            //FlxEPrdPlan.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                //for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                //{
                //    FlxEPrdPlan.Rows.Add();
                //    FlxEPrdPlan[y, "PPNo"] = dt.Rows[i]["LoadPlanNo"].ToString();
                //    FlxEPrdPlan[y, "PPDate"] = Convert.ToDateTime(dt.Rows[i]["LoadPlanDate"]).ToString("dd/MM/yyyy");
                //    FlxEPrdPlan[y, "LocationCode"] = dt.Rows[i]["LocationCode"].ToString();
                //    FlxEPrdPlan[y, "Location"] = dt.Rows[i]["LocationName"].ToString();
                //}
                FlxEPrdPlan.DataSource = dt;
                SW.SWRowHeaderNocomp(FlxEPrdPlan);
            }
        }

        private void DisplayHtTable(String PPNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.SelectMachineloadPlan("",PPNo, "SelectHt", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtProdPlanDate.Text = Convert.ToDateTime(Dt.Rows[0]["LoadPlanDate"]).ToString("dd/MM/yyyy");
                    TxtLocationCode.Text = Dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    cmbmonth.Text = Dt.Rows[0]["month"].ToString();
                    TxtYear.Text = Dt.Rows[0]["year"].ToString();
                    txtPreBy.Text = Dt.Rows[0]["Preparedby"].ToString();
                    txtAppvBy.Text = Dt.Rows[0]["Approvedby"].ToString();
                  //  TxtRemarks.Text = Dt.Rows[0]["Remarks"].ToString();
                    //TxtYear.Text = Convert.ToDateTime(Dt.Rows[0]["EntryDate"]).ToString("yyyy");Remarks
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
            DtData.Columns.Add(new DataColumn("LoadPlanNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScheduledQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OPName", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineName", typeof(string)));
            DtData.Columns.Add(new DataColumn("NormsHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("RequiredHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftHrs", typeof(string)));
            DtData.Columns.Add(new DataColumn("RequiredMinute", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));



            dtdatawono.Columns.Add(new DataColumn("LoadPlanNo", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("MachineCode", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("MachineName", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("AvailableHrs", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("RequiredHrs", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("ShortageQty", typeof(String)));
             dtdatawono.Columns.Add(new DataColumn("ExcessQty", typeof(String)));
            dtdatawono.Columns.Add(new DataColumn("SlNo", typeof(int)));


   

            for (int i = 0; i < FlxGrdSchedule.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["LoadPlanNo"] = Convert.ToString(com);
                DRow["PartNo"] = Convert.ToString(FlxGrdSchedule[i + 1, "PartNo"]);
                DRow["PartName"] = Convert.ToString(FlxGrdSchedule[i + 1, "PartName"]);
                DRow["ScheduledQty"] = Convert.ToString(FlxGrdSchedule[i + 1, "ScheduledQty"]);
                DRow["OpCode"] = Convert.ToString(FlxGrdSchedule[i + 1, "OpCode"]);
                DRow["OPName"] = Convert.ToString(FlxGrdSchedule[i + 1, "OPName"]);
                DRow["MachineCode"] = Convert.ToString(FlxGrdSchedule[i + 1, "MachineCode"]);
                DRow["MachineName"] = Convert.ToString(FlxGrdSchedule[i + 1, "MachineName"]);
                DRow["NormsHrs"] = Convert.ToString(FlxGrdSchedule[i + 1, "NormsHrs"]);
                DRow["RequiredHrs"] = Convert.ToString(FlxGrdSchedule[i + 1, "RequiredHrs"]);
                DRow["ShiftHrs"] = Convert.ToString(FlxGrdSchedule[i + 1, "ShiftHrs"]);
                DRow["RequiredMinute"] = Convert.ToString(FlxGrdSchedule[i + 1, "RequiredMinuts"]);
                DRow["SINO"] = Convert.ToInt32(i + 1);               
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            for (int i = 0, y = 1; i < FlxPrdPlan.Rows.Count - 1; i++, y++)
            {
                
                    DRow1 = dtdatawono.NewRow();
                    DRow1["LoadPlanNo"] = com.ToString();
                    DRow1["MachineCode"] = Convert.ToString(FlxPrdPlan[i + 1, "MachineCode"]);
                    DRow1["MachineName"] = Convert.ToString(FlxPrdPlan[i + 1, "MachineName"]);
                    DRow1["AvailableHrs"] = Convert.ToString(FlxPrdPlan[i + 1, "AvailableHrs"]);
                    DRow1["RequiredHrs"] = Convert.ToString(FlxPrdPlan[i + 1, "RequiredHrs"]);
                    DRow1["ShortageQty"] = Convert.ToString(FlxPrdPlan[i + 1, "ShortageQty"]);
                    DRow1["ExcessQty"] = Convert.ToString(FlxPrdPlan[i + 1, "ExcessQty"]);
                    DRow1["SlNo"] = Convert.ToInt32(i + 1);
                    dtdatawono.Rows.Add(DRow1);

             }            

            dt = BL.MachineloadPlan(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtProdPlanDate.Text, cmbmonth.Text,TxtYear.Text ,
            _intIncNo.ToString(), MdlAuto.StrUserName, SW.SWDateNow().ToString(), FlagType, DtAllocate, dtdatawono,"",txtPreBy.Text,txtAppvBy.Text  );

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                FlxPrdPlan.Rows.Count = 1;
                FlxPrdPlan.Rows.Count = 2;
                SW.SetFunctionalrights("Production", "Machine Load Analysis");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                BtnSubmit.Text = "&Submit";

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                FlxGrdSchedule.Rows.Count = 1;
                FlxGrdSchedule.Rows.Count = 2;
                CodeGen();
                txtPreBy.Text = MdlAuto.StrUserName;
               
                DataTable MainPart = new DataTable();
                MainPart = BL.SelectMachineloadPlan("","", "BatchNo", "");
                FlxGrdSchedule.Rows.Count = 1;
                if (MainPart.Rows.Count > 0)
                {
                    for (int k = 0; k < MainPart.Rows.Count; k++)
                    {
                        FlxGrdSchedule.Rows.Add();
                        FlxGrdSchedule[k + 1, "WONo"] = MainPart.Rows[k]["BatchNo"].ToString();

                    }
                    SW.SWRowHeaderNoComp(FlxGrdSchedule);
                }


                TxtLocationCode.Focus();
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
                    FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                        FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
            try
            {
                FlxGrdSchedule.Rows.Count = 1;
                DataTable Dt = new DataTable();
                Dt = BL.SelectMachineloadPlan("",PPNo, "SelectDt", "");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    FlxGrdSchedule.Rows.Count = 1;
                    for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                    {
                        FlxGrdSchedule.Rows.Add();
                        FlxGrdSchedule[y, "PartNo"] = Dt.Rows[i]["ItemCode"].ToString();
                        FlxGrdSchedule[y, "PartName"] = Dt.Rows[i]["ItemName"].ToString();
                        FlxGrdSchedule[y, "ScheduledQty"] = Dt.Rows[i]["SchQty"].ToString();
                        FlxGrdSchedule[y, "OpCode"] = Dt.Rows[i]["opcode"].ToString();
                        FlxGrdSchedule[y, "OPName"] = Dt.Rows[i]["opname"].ToString();
                        FlxGrdSchedule[y, "MachineCode"] = Dt.Rows[i]["MachineCode"].ToString();
                        FlxGrdSchedule[y, "MachineName"] = Dt.Rows[i]["MachineName"].ToString();
                        FlxGrdSchedule[y, "NormsHrs"] = Dt.Rows[i]["NormsHrs"].ToString();
                        FlxGrdSchedule[y, "RequiredHrs"] = Dt.Rows[i]["RequiredHrs"].ToString();
                        FlxGrdSchedule[y, "ShiftHrs"] = Dt.Rows[i]["ShiftHrs"].ToString();
                        FlxGrdSchedule[y, "RequiredMinuts"] = Dt.Rows[i]["RequiredMinute"].ToString();
                    }
                    SW.SWRowHeaderNocomp(FlxGrdSchedule);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                        FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                    FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                        FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                        FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
           
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Select Location ", CompanyName);
                return;
            }
            if (cmbmonth.Text == "")
            {
                MessageBox.Show("Select Month ", CompanyName);
                return;
            }
            if (TxtAccYear.Text == "")
            {
                MessageBox.Show("Select Year ", CompanyName);
                return;
            }

            
                
                int RowCount = FlxGrdSchedule.Rows.Count;
               
                DataTable MainPart = new DataTable();
                DataTable dataTable2 = new DataTable();
                DataTable dataTable3 = new DataTable();

                FlxPrdPlan.Rows.Count = 1;
                //FlxPrdPlan.Rows.Count = 2;
                FlxGrdSchedule.Rows.Count = 1;
               // FlxGrdSchedule.Rows.Count = 2;

                    DataTable Dt = new DataTable();
                    Dt = BL.SelectMachineloadPlan("",cmbmonth.Text ,"Schedule", TxtYear.Text );
                    {
                        if (Dt.Rows.Count > 0)
                        {
                            for (int k = 0; k < Dt.Rows.Count; k++)
                            {
                                FlxGrdSchedule.Rows.Add();
                                FlxGrdSchedule[k + 1, "PartNo"] = Dt.Rows[k]["PartCode"].ToString();
                                FlxGrdSchedule[k + 1, "PartName"] = Dt.Rows[k]["ItemName"].ToString();
                                FlxGrdSchedule[k + 1, "ScheduledQty"] = Dt.Rows[k]["Qty"].ToString();
                                FlxGrdSchedule[k + 1, "OpCode"] = Dt.Rows[k]["OpCode"].ToString();
                                FlxGrdSchedule[k + 1, "OPName"] = Dt.Rows[k]["OperationName"].ToString();
                                FlxGrdSchedule[k + 1, "MachineCode"] = Dt.Rows[k]["MachineCode"].ToString();
                                FlxGrdSchedule[k + 1, "MachineName"] = Dt.Rows[k]["MachineName"].ToString();
                                FlxGrdSchedule[k + 1, "NormsHrs"] = Dt.Rows[k]["NormperHour"].ToString();
                                FlxGrdSchedule[k + 1, "RequiredHrs"] = Convert.ToInt32(Convert.ToDouble( Dt.Rows[k]["Qty"].ToString())/Convert.ToDouble(Dt.Rows[k]["NormperHour"].ToString()));
                                FlxGrdSchedule[k + 1, "ShiftHrs"] = SW.SWGet_Name("NetHrsMonth", "ViwMachineHrs", "MachineCode", Dt.Rows[k]["MachineCode"].ToString());
                            }
                            SW.SWRowHeaderNoComp(FlxGrdSchedule);
                        }
                    }

                    Dt = BL.SelectMachineloadPlan("", cmbmonth.Text, "ScheduleMachine", TxtYear.Text);
                    {
                        if (Dt.Rows.Count > 0)
                        {
                            for (int k = 0; k < Dt.Rows.Count; k++)
                            {
                                FlxPrdPlan.Rows.Add();
                                FlxPrdPlan[k + 1, "MachineCode"] = Dt.Rows[k]["MachineCode"].ToString();
                                FlxPrdPlan[k + 1, "MachineName"] = Dt.Rows[k]["Machinename"].ToString();
                                FlxPrdPlan[k + 1, "AvailableHrs"] = SW.SWGet_Name("NetHrsMonth", "ViwMachineHrs", "MachineCode", Dt.Rows[k]["MachineCode"].ToString());
                                double requireHrs = 0;
                                for (int i = 0; i < FlxGrdSchedule.Rows.Count - 1; i++)
                                {

                                    if (Convert.ToString(FlxGrdSchedule[i + 1, "MachineCode"]) == Dt.Rows[k]["MachineCode"].ToString())
                                    {
                                        requireHrs = requireHrs + Convert.ToDouble(Convert.ToString(FlxGrdSchedule[i + 1, "RequiredHrs"]));
                                    }
                                   
                                }
                                FlxPrdPlan[k + 1, "RequiredHrs"] = requireHrs.ToString();

                                double  a=Convert.ToDouble(SW.SWGet_Name("NetHrsMonth", "ViwMachineHrs", "MachineCode", Dt.Rows[k]["MachineCode"].ToString()));                              
                                if (a > 0)
                                {
                                    if (Convert.ToDouble(a) > requireHrs)
                                    {
                                        FlxPrdPlan[k + 1, "ExcessQty"] = (Convert.ToDouble(SW.SWGet_Name("NetHrsMonth", "ViwMachineHrs", "MachineCode", Dt.Rows[k]["MachineCode"].ToString())) - requireHrs).ToString();
                                    }                                 

                                }
                                else
                                {
                                    FlxPrdPlan[k + 1, "ExcessQty"] = 0.00;
                                }
                                if (Convert.ToDouble(SW.SWGet_Name("NetHrsMonth", "ViwMachineHrs", "MachineCode", Dt.Rows[k]["MachineCode"].ToString())) <= requireHrs)
                                {
                                    FlxPrdPlan[k + 1, "ShortageQty"] = (requireHrs - Convert.ToDouble(SW.SWGet_Name("NetHrsMonth", "ViwMachineHrs", "MachineCode", Dt.Rows[k]["MachineCode"].ToString()))).ToString();
                                }
                            }
                            SW.SWRowHeaderNoComp(FlxPrdPlan);
                        }
                    }
            

        }

        private void FlxPrdPlan_EnterCell(object sender, EventArgs e)
        {
            //int SelectRow = FlxPrdPlan.Row;
            //if (SelectRow > 0)
            //{
            //    if (Convert.ToString(FlxPrdPlan[SelectRow, "StockQty"]) != "")
            //    {
            //        FlxPrdPlan[SelectRow, "ProducedQty"] = Convert.ToDouble(FlxPrdPlan[SelectRow, "Qty"]) - Convert.ToDouble(FlxPrdPlan[SelectRow, "StockQty"]);
            //    }
            //    else
            //    {
            //        FlxPrdPlan[SelectRow, "ProducedQty"] = Convert.ToDouble(FlxPrdPlan[SelectRow, "Qty"]);
            //    }
            //}
        }

        private void TbControl_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbControl.SelectedTab.Text == "Edit")
                {
                    FlxPrdPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Machine Load Analysis");
                    StrAction = "Save";
                    FillGrid();
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else if (TbControl.SelectedTab.Text == "Add")
                {
                    FlxPrdPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    SW.SetFunctionalrights("Production", "Machine Load Analysis");
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    DataTable MainPart = new DataTable();
                    MainPart = BL.SelectMachineloadPlan("","", "BatchNo", "");
                    FlxGrdSchedule.Rows.Count = 1;
                    if (MainPart.Rows.Count > 0)
                    {
                        for (int k = 0; k < MainPart.Rows.Count; k++)
                        {
                            FlxGrdSchedule.Rows.Add();
                            FlxGrdSchedule[k + 1, "WONo"] = MainPart.Rows[k]["BatchNo"].ToString();

                        }
                        SW.SWRowHeaderNoComp(FlxGrdSchedule);
                    }
                }
                if (StrAction == "Cancel")
                {
                    FlxPrdPlan.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    CodeGen();
                    SW.SetFunctionalrights("Production", "Machine Load Analysis");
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
                    if (Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]) != "")
                    {
                        if (FlxEPrdPlan.ColSel == 6)
                        {
                            SW.SetFunctionalrights("Production", "Machine Load Analysis");
                            StrAction = "Update";
                            TbControl.SelectedTab = Add;
                            TxtLocationName.Text = Convert.ToString(FlxEPrdPlan[selectedRow, "LocationName"]);
                            TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationName", Convert.ToString(FlxEPrdPlan[selectedRow, "LocationName"]));
                            string sp = Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]);
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtPrdPlanNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                            TxtAccYear.Text = sps[1].ToString();
                            DisplayHtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]));
                            DisplayDtTable(Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]));
                            DisplayDtTablewono(Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]));
                            SW.SWFormButtonStatus(this, "Update");
                            BtnSubmit.Enabled = true;
                            TbControl.Focus();
                            FlxEPrdPlan.Col = 1;
                            txtPreBy.Text = MdlAuto.StrUserName;
                        }
                        else if (FlxEPrdPlan.ColSel == 7)
                        {
                            SW.SetFunctionalrights("Production", "Machine Load Analysis");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }
                            FlxEPrdPlan.Col = 1;
                            if (SW.ChkReverseData("This Production Planing No", "Tbl_CapcityPlanHd", "ProductionPlanNo", Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]), "", "", "Capacity Plan"))
                            {
                                //if (SW.ChkReverseData("This Production Planing No", "Tbl_SCPOHd", "JobInitiationNo", Convert.ToString(FlxEPrdPlan[selectedRow, "PPNo"]), "", "", "Subcontrator PO"))
                                //{

                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.SelectMachineloadPlan("", Convert.ToString(FlxEPrdPlan[selectedRow, "LoadPlanNo"]), "Delete", "");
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
            try
            {

                //DataTable MainPart = new DataTable();
                //FlxPrdPlan.Rows.Count = 1;
                //MainPart = BL.SelectMachineloadPlan("",EntryNo, "SelectDt1", "");
                //FlxGrdSchedule.Rows.Count = 1;
                //if (MainPart.Rows.Count > 0)
                //{ 
                //    for (int k = 0; k < MainPart.Rows.Count; k++)
                //    {
                //        FlxPrdPlan.Rows.Add();

                //        //DRow1["LoadPlanNo"] = com.ToString();
                //        //DRow1["MachineCode"] = Convert.ToString(FlxPrdPlan[i + 1, "MachineCode"]);
                //        //DRow1["MachineName"] = Convert.ToString(FlxPrdPlan[i + 1, "MachineName"]);
                //        //DRow1["AvailableHrs"] = Convert.ToString(FlxPrdPlan[i + 1, "AvailableHrs"]);
                //        //DRow1["RequiredHrs"] = Convert.ToString(FlxPrdPlan[i + 1, "RequiredHrs"]);
                //        //DRow1["ShortageQty"] = Convert.ToString(FlxPrdPlan[i + 1, "ShortageQty"]);
                //        //DRow1["ExcessQty"] = Convert.ToString(FlxPrdPlan[i + 1, "ExcessQty"]);
                //        //DRow1["SlNo"] = Convert.ToInt32(i + 1);

                //        //FlxPrdPlan[k + 1, "WONo"] = MainPart.Rows[k]["wono"].ToString();
                //        //FlxPrdPlan[k + 1, "Select"] = Convert.ToBoolean(true);
                //        FlxPrdPlan[k + 1, "MachineCode"] = MainPart.Rows[k]["MachineCode"].ToString();
                //        FlxPrdPlan[k + 2, "MachineName"] = MainPart.Rows[k]["MachineName"].ToString();
                //        FlxPrdPlan[k + 3, "AvailableHrs"] = MainPart.Rows[k]["AvailableHrs"].ToString();
                //        FlxPrdPlan[k + 4, "RequiredHrs"] = MainPart.Rows[k]["RequiredHrs"].ToString();
                //        FlxPrdPlan[k + 5, "ShortageQty"] = MainPart.Rows[k]["ShortageQty"].ToString();
                //        FlxPrdPlan[k + 6, "ExcessQty"] = MainPart.Rows[k]["ExcessQty"].ToString();
                //    }
                //    SW.SWRowHeaderNoComp(FlxPrdPlan);
                //}
                FlxPrdPlan.Rows.Count = 1;
                DataTable Dt = new DataTable();
                Dt = BL.SelectMachineloadPlan("", EntryNo, "SelectDt1", "");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    FlxPrdPlan.Rows.Count = 1;
                    for (int i = 0, y = 1; i < Dt.Rows.Count; i++, y++)
                    {
                        FlxPrdPlan.Rows.Add();
                        FlxPrdPlan[y, "MachineCode"] = Dt.Rows[i]["MachineCode"].ToString();
                        FlxPrdPlan[y, "MachineName"] = Dt.Rows[i]["MachineName"].ToString();
                        FlxPrdPlan[y, "AvailableHrs"] = Dt.Rows[i]["AvailableHrs"].ToString();
                        FlxPrdPlan[y, "RequiredHrs"] = Dt.Rows[i]["RequiredHrs"].ToString();
                        FlxPrdPlan[y, "ShortageQty"] = Dt.Rows[i]["ShortageQty"].ToString();
                        FlxPrdPlan[y, "ExcessQty"] = Dt.Rows[i]["ExcessQty"].ToString();
                    
                    }
                    SW.SWRowHeaderNocomp(FlxGrdSchedule);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtProdPlanNo.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectMachineloadPlan("", "", "FillGrid", MdlAuto.StrAccYear);
            
            if (dt.Rows.Count > 0)
            {
                FlxEPrdPlan.DataSource = dt;
                SW.SWRowHeaderNocomp(FlxEPrdPlan);
            }
        }

        private void TxtProdPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Edit");
                FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                        FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                    dt = BL.SelectMachineloadPlan("",TxtProdPlanNo.Text, "TextChanged", "");
                    //FlxEPrdPlan.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        //for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        //{
                        //    FlxEPrdPlan.Rows.Add();
                        //    FlxEPrdPlan[y, "PPNo"] = dt.Rows[i]["LoadPlanNo"].ToString();
                        //    FlxEPrdPlan[y, "PPDate"] = Convert.ToDateTime(dt.Rows[i]["LoadPlanDate"]).ToString("dd/MM/yyyy");
                        //    FlxEPrdPlan[y, "Locationcode"] = dt.Rows[i]["Locationcode"].ToString();
                        //    FlxEPrdPlan[y, "Location"] = dt.Rows[i]["LocationName"].ToString();
                        //}
                        FlxEPrdPlan.DataSource = dt;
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
            //    FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
            //{
            //    if (e.KeyCode != Keys.Escape)
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Employee");
            //            FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void txtAppvBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Employ");
                FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                    FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
                    FrmView FrmV = new FrmView(this, "MachineLoadAnalysis");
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
    }
}
