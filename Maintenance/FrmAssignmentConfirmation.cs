using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
//using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmAssignmentConfirmation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        String schtype = "";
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
        public FrmAssignmentConfirmation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmAssignmentConfirmation_Load(object sender, EventArgs e)
        {
           
            try
            {
                CodeGen();
                SW.SetFunctionalrights("Maintenance", "Assignment Confirmation");
                String Username = MdlAuto.StrLoginEmployeeCode;
                DataTable dt = new DataTable();
                fillgrid();
                dt = BL.EmpAssignSelect("EmpDetail", Username,"","","","");
                if (dt.Rows.Count > 0)
                {
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                    TxtEmp.Text = dt.Rows[0]["EmployeeName"].ToString();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void fillgrid()
        {
            DataTable dt1 = new DataTable();
            dt1 = BL.EmpAssignfill("", "Fill", "0", "10","");
          //  SFlxGrdMacChkMap.DataSource = dt1;
            SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    SFlxGrdMacChkMap.Rows.Add();
                    SFlxGrdMacChkMap[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                  //  MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 1] =  dt1.Rows[i]["LocationCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 2] = dt1.Rows[i]["AssconfNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 3] = dt1.Rows[i]["TransactionNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 4] = dt1.Rows[i]["TransactionDate"].ToString();
                    SFlxGrdMacChkMap[i + 1, 5] =  dt1.Rows[i]["Pending"].ToString();
                 
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                        
                    case "TransNo":
                      //  SW.SWComSearch("MaintenanceScheduleConfCallsearch", "ACTRANSNO", "TransNo", "", "", "", "", "", "", "", "", "");
                        SW.SWComSearch("MaintenanceScheduleConfCallsearch", "TransationNo", "TransNo", "", "", "", "", "", "", "", "", "");
                        break;

                    case "Pending":
                        SW.SWComSearch("MaintenanceScheduleConfCallsearch", "PendingTask", "Pending", MdlAuto.StrLoginEmployeeCode, "", "", "", "", "", "", "", "");

                        //SW.SWComSearch("USPS_EmployeeAssigning", "Pending1", MdlAuto.StrLoginEmployeeCode, "", "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "BDMAINLOCATION", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
             

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "TransNo":
                      //TxtTransNo .Text = FrmViewNew.listvar ;
                      //TxtTransDate.Text = FrmViewNew.ListSubVar;
                        Txttransactionno.Text = FrmViewNew.listvar;
                        TxtTransactionDate.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Pending":
                        TxtTransNo.Text = FrmViewNew.listvar;
                        txtentryno.Text = FrmViewNew.ListSubVar;
                      //  TxtTransDate.Text = FrmViewNew.ListSubVar1;
                        txtmaintanenceschedule.Text = FrmViewNew.ListSubVar1;
                        filldtdata();
                        txtpending.Text = FrmViewNew.ListSubVar2;
                        txtitemName.Text = SW.SWGet_Name("ItemName", "tbl_itemhd", "ItemCode", FrmViewNew.ListSubVar2);
                        txtEmpAssigndate.Text = FrmViewNew.ListSubVar3;
                        schtype = FrmViewNew.ListSubVar4;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Pending");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtTransNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Pending");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                        FrmV.ShowDialog(this);
                    }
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

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Pending");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                        FrmV.ShowDialog(this);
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

        public void filldtdata()
        {
            try
            {
                string etimetomin, etimetosec;
                string atimetomin, atimetosec;
                double etimetomin1=0.0, etimetosec1 = 0.0  , tottime = 0.0;;
                double atimetomin1 = 0.0, atimetosec1 = 0.0;
                double etotalsec = 0.0, atotalsec = 0.0;
             
                DataTable DT = new DataTable();
                TimeSpan ts1 = new TimeSpan();
                // DT = BL.SelectGriddata(txtmaintanenceschedule.Text, "Checkmode", "", "", "", "", "", "", "", "", "");
                DT = BL.SelectGriddata(txtentryno.Text, "Checkmode", "", "", "", "", "", "", "", "", "");
                FlxGrdMacChkMap.Rows.Count = 2;
              
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {                                            
                       FlxGrdMacChkMap.Rows.Add();
                        FlxGrdMacChkMap[i + 1, 1] = SW.SWGet_Name("CheckCode", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                        FlxGrdMacChkMap[i + 1, 2] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                        FlxGrdMacChkMap[i + 1, 3] = SW.SWGet_Name("ModeofCheck", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                        FlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("Specification", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                        FlxGrdMacChkMap[i + 1, 5] = DT.Rows[i]["TotalTime"].ToString();
                        string sp = (DT.Rows[i]["TotalTime"].ToString());
                      
                        ts1 = ts1 + TimeSpan.Parse(DT.Rows[i]["TotalTime"].ToString());
                        //string[] sps;
                        //sps = sp.Split(":".ToCharArray());
                        //etimetomin = sps[0];
                        //etimetosec = sps[1];
                        //etimetomin1 = etimetomin1 + Convert.ToDouble(etimetomin);
                        //etimetosec1 = etimetosec1 + Convert.ToDouble(etimetosec);
                      
                    }
                    txtestime.Text = ts1.ToString();
                    //int k1 = FlxGrdMacChkMap.Rows.Count;
                    //SW.SWRowHeaderNocomp(FlxGrdMacChkMap);
                    //etotalsec = (etimetomin1 * 60) + etimetosec1;
                    //tottime = Math.Round(etotalsec / 60, 2);

                    ////TimeSpan ts2 = TimeSpan.Parse(tottime.ToString());
                    ////txtestime.Text = ts2.ToString();
                    //TimeSpan t1 = TimeSpan.Parse("00:00");
                    //string t3 = Math.Round(tottime, 2).ToString();
                    //string t4 = t3.Replace(".", ":");
                    //TimeSpan t2 = TimeSpan.Parse(t4.ToString());
                    //string estimatedtime = t2.ToString();
                    //string T5 = estimatedtime.Replace(".", ":");
                    //txtestime.Text = T5.ToString();
                                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        public void tottimecalc()
        {
            int currentrow = FlxGrdMacChkMap.Row;
            string atimetomin, atimetosec;
            double atimetomin1 = 0.0, atimetosec1 = 0.0, totactualtime = 0.0, totactualtime1 = 0.0;
            double actualtime = 0.0;
            TimeSpan ss2 = new TimeSpan();
            TimeSpan ss3 = new TimeSpan();   
            for (int i = 1; i < FlxGrdMacChkMap.Rows.Count; i++)
            {
                 //tstot1=TimeSpan.Parse(FlxGrdMacChkMap[i, 6].ToString());
                if (Convert.ToString (FlxGrdMacChkMap[i, 6]) != "")
                {
                 //   tstot = tstot + tstot1;
                    ss2 = ss2 + TimeSpan.Parse(Convert.ToDateTime(FlxGrdMacChkMap[i, 6]).ToString("HH:mm"));
                    //ss3 = ss2 + TimeSpan.Parse(FlxGrdMacChkMap[i, 6].ToString());
                    txtacttime.Text = ss2.ToString();
                    //string sp1 = (FlxGrdMacChkMap[i, 6].ToString());
                    //string[] sps1, sps2;
                    //sps1 = sp1.Split("".ToCharArray());
                    //string sp2 = sps1[1];
                    //sps2 = sp2.Split(":".ToCharArray());
                    //atimetomin = sps2[0];
                    //atimetosec = sps2[1];
                    ////atotalsec =Convert.ToDouble( atimetomin) +Convert.ToDouble( atimetosec);
                    //atimetomin1 = atimetomin1 + Convert.ToDouble(atimetomin);
                    //atimetosec1 = atimetosec1 + Convert.ToDouble(atimetosec);
                }
            }
            //txtacttime.Text = tstot.ToString();
            //totactualtime1 = (atimetomin1 * 60) + atimetosec1;
          
            //totactualtime = (totactualtime1 / 60);
            ////TimeSpan ts1 = TimeSpan.Parse(totactualtime.ToString ());
            ////txtacttime.Text = ts1.ToString();
               
            //TimeSpan t1 = TimeSpan.Parse("00:00");
            //string t3 = Math.Round(totactualtime, 2).ToString();
            //string t4 = t3.Replace(".", ":");
            //TimeSpan t2 = TimeSpan.Parse(t4.ToString());
            //string acttime = t2.ToString();
            //string T5 = acttime.Replace(".", ":");
            //txtacttime.Text = T5.ToString();
                      
           // TimeSpan t1 = TimeSpan.Parse("00:00");
           // string t3 = Math .Round (totactualtime,2).ToString();
           //// string t4 = t3.Replace(".", ":");
           // TimeSpan t2 = TimeSpan.Parse(t3.ToString());

           // txtacttime.Text = t2.TotalHours.ToString("00:00");
        }

        private void FlxGrdMacChkMap_LeaveCell(object sender, EventArgs e)
        {

            tottimecalc();
         
          

        }
        private void FlxGrdMacChkMap_LeaveEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

           
           

        }
        
        private void txtmaintanenceschedule_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                tottimecalc();
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    //if ((TxtSchedule.Text == "Daily") || (TxtSchedule.Text == "Weekly"))
                    //{
                    //    cbomonth.Tag = "S Month";
                    //}
                
                        //if (SW.SWFlxGridValidate(FlxMainSchedule))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                StrAction = "Cancel";
                                SW.SWFormButtonStatus(this, StrAction);

                                SW.SWCntrlsClear(this);
                                FlxGrdMacChkMap.Rows.Count = 1;
                                CodeGen();
                                //FillGrid("Show");
                                //FillGrid("Fill");
                              
                            }
                        }
                    }

                
                //if (BtnSubmit.Text == "&Submit")
                //{
                //    StrAction = "Save";
                //}
                //if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                //    ChangeRecord(StrAction);
                 
                //    FlxGrdMacChkMap.Rows.Count = 1;
                //}
                else if (BtnSubmit.Text != "&Submit") 
                {
                    StrAction = "Update";
                    //if (BtnSubmit.Text != "&Submit")
                    //{
                        //if (SW.ChkReverseData("This Maintenance ScheduleNo", "Tbl_MainScheduleConfHd", "SchEntryNo", TxtLocCode.Text + txtEntryNo.Text + "/" + txtAccYear.Text, "", "", "Maintenance Schedule Confirmation") == false)
                        //{
                        //    return;
                        //}
                        //else
                        //{
                        //if (SW.ValidateForm(this))
                        //{
                            // if (SW.SWFlxGridValidate(FlxMainSchedule))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, StrAction);
                                    SW.SWCntrlsClear(this);
                                    FlxGrdMacChkMap.Rows.Count = 1;
                                    // FillGrid("Show");
                                    //FillGrid("Fill");
                                }
                            }
                        //}

                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            //dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com = TxtTransNo.Text  ;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("PreparedBy", typeof(string)));
            DtData.Columns.Add(new DataColumn("SchEntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CheckListCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CheckPoints", typeof(string)));
            DtData.Columns.Add(new DataColumn("ModeofCheck", typeof(string)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtData.Columns.Add(new DataColumn("EstimatedTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("ActualTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("Empassigndate", typeof(string)));
            DtData.Columns.Add(new DataColumn("AssconfNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CheckData", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));

            for (int i = 1; i < FlxGrdMacChkMap.Rows.Count - 1  ; i++)
            {
                //string m = Convert.ToString(FlxGrdMacChkMap.Rows[i][7]);
                //if (string.IsNullOrEmpty(Convert.ToString(FlxGrdMacChkMap.Rows[i][7])) == false)
                //{
                String Approved = Convert.ToString(FlxGrdMacChkMap[i, 7]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                //if (ChkApproved == "1")
                //{
                    DRow = DtData.NewRow();
                    DRow["LocationCode"] = TxtLocCode.Text;
                    DRow["TransactionNo"] = Convert.ToString(com);
                    DRow["TransactionDate"] = Convert.ToDateTime(TxtTransDate.Text).ToString("dd/MM/yyyy");
                    DRow["PreparedBy"] = TxtEmp.Text;
                    DRow["SchEntryNo"] = txtentryno.Text;
                    DRow["CheckListCode"] = Convert.ToString(FlxGrdMacChkMap.Rows[i][1]);
                    DRow["CheckPoints"] = Convert.ToString(FlxGrdMacChkMap.Rows[i][2]);
                    DRow["ModeofCheck"] = Convert.ToString(FlxGrdMacChkMap.Rows[i][3]);
                    DRow["Specification"] = Convert.ToString(FlxGrdMacChkMap.Rows[i][4]);
                    DRow["EstimatedTime"] = Convert.ToString(FlxGrdMacChkMap.Rows[i][5]);
                    DRow["ActualTime"] = Convert.ToString(Convert.ToDateTime(FlxGrdMacChkMap.Rows[i][6]).ToString("HH:mm"));

                    DRow["Empassigndate"] = txtmaintanenceschedule.Text;
                    DRow["AssconfNo"] = txtassignconfir.Text;
                    DRow["CheckData"] = ChkApproved;
                    DRow["Remarks"] = Convert.ToString(FlxGrdMacChkMap.Rows[i][8]);

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                //}

                //}
            }

            string ts1 = txtacttime.Text;
          //  string ts2 = ts1.Substring(0, 4);
            TimeSpan ts = TimeSpan.Parse(txtestime.Text) - TimeSpan.Parse(txtacttime .Text );
          txttdt.Text = ts.ToString();



            DataTable dt = new DataTable();
         //   double dtime = 0.0, downtime = 0.0, totactualtime =0.0;
         //   string sp ,sp1;
         //   sp = txtacttime.Text;
         //   sp1 = txtestime.Text;

         //   string[] sps,sps1;
         //   sps = sp.Split(":".ToCharArray());
         //   double acttimemin=0.0, acttimesec = 0.0,totactualsec = 0.0;

         //   acttimemin = acttimemin + Convert .ToDouble ( sps[0]) * 60;
         //   acttimesec = acttimesec + Convert.ToDouble(sps[1]);
         //   totactualsec = acttimemin + acttimesec;
         //   totactualtime = totactualsec / 60; 
         //   TimeSpan t1 = TimeSpan.Parse("00:00");
         //   string t3 = Math.Round(totactualtime, 2).ToString();
         //  string t4 = t3.Replace(".", ":");
         //   TimeSpan t2 = TimeSpan.Parse(t4.ToString());
         //   txtacttime.Text = t2.ToString();

         //   double ecttimemin = 0.0, ecttimesec = 0.0, totestime = 0.0;

         //   sps1 = sp1.Split(":".ToCharArray());
         //   double esttimemin = 0.0, esttimesec = 0.0, totestseconds = 0.0;
         //   esttimemin = esttimemin + Convert.ToDouble(sps1[0]) * 60;
         //   ecttimesec = ecttimesec + Convert.ToDouble(sps1[1]);
         //   totestseconds = esttimemin + ecttimesec;
         //   totestime = totestseconds / 60;
         //   TimeSpan t12 = TimeSpan.Parse("00:00");
         //   string t13 = Math.Round(totestime, 2).ToString();
         //   string t14 = t13.Replace(".", ":");
         //   TimeSpan t10 = TimeSpan.Parse(t14.ToString());
         //   txtestime .Text = t10.ToString();
         //   TimeSpan t11 = t10 - t2;

         ////   double totdowntime = Convert.ToDouble(txtestime.Text) - Convert.ToDouble(txtacttime.Text);
         //   txttdt.Text = t11.ToString();
            string empcode =  MdlAuto.StrLoginEmployeeCode ;
            int incnoo = Convert.ToInt16(txtassignconfir.Text.Substring(2));
            dt = BL.AssignconfInsert(TxtLocCode.Text, TxtLocName.Text, MdlAuto.StrAccYear, com.ToString(), TxtTransDate.Text, TxtEmp.Text, txtpending.Text,
                txtentryno.Text, txtRemarks.Text, FlagType, DtAllocate, txtestime.Text, txtacttime.Text, txttdt.Text, txtEmpAssigndate.Text,
                Convert.ToInt16(txtassignconfir.Text.Substring(2)), txtassignconfir.Text, empcode, schtype);

            ErrorResult = BL.checkErrorinDatatable(dt);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                TxtTransDate.Clear();
                txtEmpAssigndate.Clear();
                schtype = "";
               CodeGen();
              
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                String Username = MdlAuto.StrLoginEmployeeCode;
                DataTable dt = new DataTable();
                dt = BL.EmpAssignSelect("EmpDetail", Username,"","","","");
                if (dt.Rows.Count > 0)
                {

                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = dt.Rows[0]["LocationName"].ToString();
                    TxtEmp.Text = dt.Rows[0]["EmployeeName"].ToString();
                    TxtTransDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
                if (TxtLocCode.Text != "" & BtnSubmit.Text == "&Submit")
                {
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtJobOrdDate.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtJobOrdDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    _intIncNo = SW.SWGetMaxCode("Tbl_AssignconfHd", "IncNo", "", "", "", "");
                    if (_intIncNo == null)
                    {
                        _intIncNo = 0;
                    }
                    else
                    {

                    }
                    txtassignconfir.Text = "AC" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                   // txtEmpAssigndate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
               
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Assignment Confirmation");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdMacChkMap.Rows.Count = 1;
                FlxGrdMacChkMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                fillgrid();
              
            }
        }
        private void txtpending_DoubleClick(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    Callsearch("Pending");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
            //    FrmV.ShowDialog(this);
            //}

        }
        private void txtpending_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Pending");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                        FrmV.ShowDialog(this);
                    }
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

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtpending_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            Callsearch("Pending");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
            //            FrmV.ShowDialog(this);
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

        private void TxtSMacCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtSMacCode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSMacCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtSMacCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSMacCode_Leave(object sender, EventArgs e)
        {

        }

        private void txttransactionno_DoubleClick(object sender, EventArgs e)
        {
          
        }

        private void transno_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TransNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            
        }

   

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {
            fillgrid1();
        }
        public void fillgrid1()
        {
            DataTable dt1 = new DataTable();
            dt1 = BL.EmpAssignfill("", "Fill1", "0", "10","");
            //  SFlxGrdMacChkMap.DataSource = dt1;
            SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    SFlxGrdMacChkMap.Rows.Add();
                    SFlxGrdMacChkMap[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                    //  MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 1] = dt1.Rows[i]["LocationCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 2] = dt1.Rows[i]["AssconfNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 3] = dt1.Rows[i]["TransactionNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 4] = Convert.ToDateTime(dt1.Rows[i]["TransactionDate"]).ToString("dd/MM/yyyy");
                    SFlxGrdMacChkMap[i + 1, 5] = dt1.Rows[i]["Pending"].ToString();

                }
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (Txttransactionno.Text != "")
            {
                 DataTable dt1 = new DataTable();
                 dt1 = BL.EmpAssignfill(Txttransactionno.Text, "Fill2", "0", "10", TxtTransactionDate.Text);
            //  SFlxGrdMacChkMap.DataSource = dt1;
            SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    SFlxGrdMacChkMap.Rows.Add();
                    SFlxGrdMacChkMap[i + 1, 0] = dt1.Rows[i]["RowNumber"].ToString();
                    //  MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 1] = dt1.Rows[i]["LocationCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 2] = dt1.Rows[i]["AssconfNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 3] = dt1.Rows[i]["TransactionNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 4] = Convert.ToDateTime(dt1.Rows[i]["TransactionDate"]).ToString("dd/MM/yyyy");
                    SFlxGrdMacChkMap[i + 1, 5] = dt1.Rows[i]["Pending"].ToString();

                }
            }
                
            }
            else
            {
                MessageBox.Show("TransactionNo is Must");
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMacVsChkMap("Show", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
            else if (rowCount % PageSize == 0)
            {
                this.TotalPage += 1;
            }

        }
        public void   DisplayHeaderTable(String flag, String Transno , String TransDate)
         {
             DataTable dt1 = new DataTable();
             dt1 = BL.EmpAssignfill(Transno, "SelectHd", "0", "10",TransDate );
             TxtTransNo.Text = dt1.Rows[0]["TransactionNo"].ToString();
             TxtTransDate.Text = dt1.Rows[0]["TransactionDate"].ToString();
             TxtLocName .Text = dt1 .Rows [0]["LocationName"].ToString ();
             TxtEmp.Text = dt1.Rows[0]["Employeename"].ToString();
             txtpending.Text = dt1.Rows[0]["Pending"].ToString();
             txtRemarks.Text = dt1.Rows[0]["Remarks"].ToString();
             txtEmpAssigndate.Text = dt1.Rows[0]["Empassigndate"].ToString();
             txtmaintanenceschedule.Text = dt1.Rows[0]["Empassigndate"].ToString();
             txtestime.Text = dt1.Rows[0]["TotalEstimatedTime"].ToString();
             txtacttime.Text = dt1.Rows[0]["TotalActualTime"].ToString();
             txttdt.Text = dt1.Rows[0]["TotalDownTime"].ToString();
             txtassignconfir.Text = dt1.Rows[0]["AssconfNo"].ToString();
          }
        public void DisplayDt(String flag, String Transno,String TransDate)
        {
            DataTable dt1 = new DataTable();
                
            DataTable DT = new DataTable();
            dt1 = BL.EmpAssignfill(Transno, "SelectDt", "0", "10",TransDate );

            FlxGrdMacChkMap.Rows.Count = 1;
            if (dt1.Rows.Count > 0)
            {
                for (int i = 0; i < dt1.Rows.Count; i++)
                {
                    FlxGrdMacChkMap.Rows.Add();
                    FlxGrdMacChkMap[i + 1, 1] =  dt1.Rows[i]["CheckListCode"].ToString();
                    FlxGrdMacChkMap[i + 1, 2] = dt1.Rows[i]["CheckPoints"].ToString();
                    FlxGrdMacChkMap[i + 1, 3] = dt1.Rows[i]["ModeofCheck"].ToString();
                    FlxGrdMacChkMap[i + 1, 4] =  dt1.Rows[i]["Specification"].ToString();
                    FlxGrdMacChkMap[i + 1, 5] = dt1.Rows[i]["EstimatedTime"].ToString();
                    FlxGrdMacChkMap[i + 1, 6] = dt1.Rows[i]["ActualTime"].ToString();
                    FlxGrdMacChkMap[i + 1, 8] = dt1.Rows[i]["Remarks"].ToString();
                    FlxGrdMacChkMap[i + 1, 9] = dt1.Rows[i]["Empassigndate"].ToString();
                    if (Convert.ToString(dt1.Rows[i]["CheckData"]) == "1")
                    {
                        FlxGrdMacChkMap[i + 1, 7] = true;
                    }
                    else
                    {
                        FlxGrdMacChkMap[i + 1, 7] = false;
                    }
                }
             
                SW.SWRowHeaderNocomp(FlxGrdMacChkMap);
            }
        }
        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMacChkMap.MouseRow > 0)
            {
                int selectedRow = SFlxGrdMacChkMap.Row;

                if (SFlxGrdMacChkMap.ColSel == 6)
                {
                    SW.SetFunctionalrights("Maintenance", "Assignment Confirmation");
                    StrAction = "Update";
                    SW.SWFormButtonStatus(this, "Update");
                    TxtLocCode.Text = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]);
                    //if (!SW.ChkReverseDataFour("This Item Code", "Tbl_AssignconfHd", "MainCode", MainCode, "MainType", Convert.ToString(CmbMainType.Text), "ItemCode", ItemCode, "DummyNo", DummyNo, "Maintenance Schedule"))
                    //{
                    //    BtnSubmit.Enabled = false;
                    //}
                    
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayHeaderTable("SelectHd", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), Convert.ToString(( SFlxGrdMacChkMap[selectedRow, 3])));
                    DisplayDt("SelectDt", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), Convert.ToString(SFlxGrdMacChkMap[selectedRow, 3]));
                    TbCtrlMacChkMap.SelectedTab = Add;
                    SFlxGrdMacChkMap.Col = 1;
                    FlxGrdMacChkMap.Col = 2;
                }

                else if (SFlxGrdMacChkMap.ColSel == 7)
                {
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    SW.SetFunctionalrights("Maintenance", "Assignment Confirmation");
                    SFlxGrdMacChkMap.Col = 1;
                    //if (SW.ChkReverseDataFour("This Maintenance Category Code", "Tbl_MachMainScheduleHd", "MainCode", MaintenCategory, "MainType", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "ItemCode", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 3]), "DummyNo", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]), "Maintenance Schedule"))
                    //{
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            
                            String DDummyNo = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]);

                            string TempDummyNo = SW.SWGet_Name("AssconfNo", "Tbl_AssignconfHd", "AssconfNo", DDummyNo);
                            if (DDummyNo == TempDummyNo)
                            {
                                //SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DisplayHeaderTable("SelectHd", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), Convert.ToString(SFlxGrdMacChkMap[selectedRow, 4]));
                                DisplayDt("SelectDt", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), Convert.ToString(SFlxGrdMacChkMap[selectedRow, 4]));

                                DeleteDtData = BL.SelectdelAssignConf(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "Delete", "", "", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 3]));
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    FlxGrdMacChkMap.Rows.Count = 1;
                                    FlxGrdMacChkMap.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    
                                    if (SFlxGrdMacChkMap.Rows.Count > 1)
                                    {
                                        fillgrid ();
                                        CmbPageSize.SelectedIndex = 1;
                                        CmbPageSize.SelectedIndex = 0;
                                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                        fillgrid1 ();
                                        FlxGrdMacChkMap.Col = 2;
                             
                                    }
                                    else
                                    {
                                        fillgrid ();
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        BtnFirst.Visible = false;
                                        BtnLast.Visible = false;
                                        BtnPrevious.Visible = false;
                                        BtnNext.Visible = false;
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        fillgrid1 ();
                                        FlxGrdMacChkMap.Col = 2;
                                        
                                    }
                                }

                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                            else
                            {
                                MessageBox.Show("Selected Data is Already Deleted", SW.strCompanyName);
                                fillgrid1();
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                                fillgrid();
                                FlxGrdMacChkMap.Col = 2;
                            }
                        }
                    }
                }

            }

        private void FlxGrdMacChkMap_TextChanged(object sender, EventArgs e)
        {
            //int currentrow =FlxGrdMacChkMap.Row;
            //string atimetomin, atimetosec;
            //double atimetomin1 = 0.0, atimetosec1 = 0.0, totactualtime = 0.0, totactualtime1 = 0.0;
            //for (int i = 0; i < FlxGrdMacChkMap.Rows.Count; i++)
            //{
            //    if (Convert.ToString(FlxGrdMacChkMap[currentrow,6]) != "")
            //    {
            //    string sp1 = (FlxGrdMacChkMap[i + 1, 6].ToString());
            //    string[] sps1;
            //    sps1 = sp1.Split(":".ToCharArray());
            //    atimetomin = sps1[0];
            //    atimetosec = sps1[1];
            //    //atotalsec =Convert.ToDouble( atimetomin) +Convert.ToDouble( atimetosec);
            //    atimetomin1 = atimetomin1 + Convert.ToDouble(atimetomin);
            //    atimetosec1 = atimetosec1 + Convert.ToDouble(atimetosec);
            //    }
            //}
            //totactualtime1 = atimetomin1 + atimetosec1;
            //txtacttime.Text = (totactualtime1 / 60).ToString();
        }

        private void Txttransactionno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("TransNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                        FrmV.ShowDialog(this);
                    }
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

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void Txttransactionno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("TransNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                        FrmV.ShowDialog(this);
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {


        }

        private void FlxGrdMacChkMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWTime(keyascii, textBox1);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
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

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            TimeSpan ts1 = new TimeSpan();
            //double times1 = 0.0;
            //times1 = times1 + double.Parse(textBox1.Text);
            ts1 = ts1 + TimeSpan.Parse(textBox1.Text);
            txtacttime.Text = ts1.ToString();
            //ts1 = TimeSpan.Parse(times1.ToString ());
        }

        private void txtassignconfir_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {

            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 1; i < FlxGrdMacChkMap.Rows.Count; i++)
                {
                    FlxGrdMacChkMap[i, 7] = true;
                }
            }
            else
            {
                for (int i = 1; i < FlxGrdMacChkMap.Rows.Count; i++)
                {
                    FlxGrdMacChkMap[i, 7] = false;
                }
            }
        }

        private void TxtTransDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtTransDate);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "AssigningmentConfirmation");
                FrmV.ShowDialog(this);
            }
        }


   

     
        //}

      

    }
}
