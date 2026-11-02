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
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMeterReadingdetails : Form
    {
        // SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();

        String StrAction, StrErrorResult, ShowRecord,ShortName, TmpInc;
        int _intIncNo;

        DataTable dt = new DataTable();
        int i = 1;
        int Count = 0;

        SqlConnection con;
        SqlCommand cmd;
             
        DataTable DtInsert = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DataRow = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtData1 = new DataTable();

       
                 


        public FrmMeterReadingdetails()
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

        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_MeterReading", "IncNo", "LocationCode", TxtLocCode.Text, "AccYear", TxtAccYear.Text);
                    TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtEntryDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                //**//  
                case "Location":
                    SW.SWComSearch("ProductionCallsearch1", "Location", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "AssertCode":
                    SW.SWComSearch("ProductionCallsearch1", "AssertCode", "AssertCode", "", "", "", "", "", "", "", "", "");
                    break;           

                case "Employee":
                    SW.SWComSearch("ProductionCallsearch1", "Employee", "Employee", "", "", "", "", "", "", "", "", "");
                    break;
                //case "EntryNo":
                //    SW.SWComSearch("ProductionCallsearch", "EntryNo", "EntryNo", TxtSItemCode.Text, TxtFrom.Text,TxtTo.Text,"", "", "", "","","");
                //    break;
                case "MeterItemCode":
                    SW.SWComSearch("ProductionCallsearch1", "MeterItemCode", "MeterItemCode", TxtSProdNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                    break;
                case "EntryNo":
                    SW.SWComSearch("ProductionCallsearch1", "EntryNo", "EntryNo", TxtSItemCode.Text, "", "", "", "", "", "", TxtFrom.Text, TxtTo.Text);
                    break;
                //case "Filter4":
                //    SW.SWComSearch("ProductionCallsearch", "Filter4", "Filter4", TxtSJobCardNo.Text, TxtSItemCode.Text, TxtSProdNo.Text, TxtSBinNo.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                //    break;
                //case "Filter5":
                //    SW.SWComSearch("ProductionCallsearch", "Filter5", "Filter5", TxtSJobCardNo.Text, TxtSReItemCode.Text, TxtSProdNo.Text, TxtSBinNo.Text, "", "", "", TxtFrom.Text, TxtTo.Text);
                //    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "SLocation":
                    TxtSLocationCode.Text = FrmViewNew.listvar;
                    break;
                case "Location":
                    TxtLocCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    //int Start;
                    //Start = Convert.ToInt32(SW.SWGetMaxCodeNew("Tbl_MeterReading", "IncNo", "", "", "", ""));
                    //String c = Convert.ToString(SW.SWGet_Name("EntryNo", "Tbl_MeterReading", "IncNo",(Start-1).ToString()));
                    //String d = Convert.ToString(SW.SWGet_Name("StartReading", "Tbl_MeterReading", "EntryNo", c));
                    ////SW.SWGet_MaxName("StartReading", "Tbl_MeterReading", "", "");
                    //TxtStartRead.Text = d.ToString();
                              
                    break;

                case "AssertCode":
                    TxtStartRead.Clear();
                    if ((SW.ChkRepeatDataThree("Tbl_MeterReading", "ItemCode", FrmViewNew.listvar, "MeterType", Cmbtype.Text, "EntryDate", Convert.ToDateTime(TxtEntryDt.Text).ToString("yyyy-MM-dd"))) == false)
                    {
                        MessageBox.Show("The ItemCode  " + FrmViewNew.listvar + "  is already Exist", SW.strCompanyName);
                        return;
                    }
                    else
                    {
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                    }
                    StartReading();
                    
                    break;

                case "EntryNo":
                    TxtSProdNo.Text = FrmViewNew.listvar;
                    break;
                case "MeterItemCode":
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    TxtSItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertLocation(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertLocation(StrFlagtype);
            }
        }

        private void InsertLocation(String Type)
        {

            DataTable dt = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("StartTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("EndTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalMins", typeof(String)));
            DtData.Columns.Add(new DataColumn("TotalHours", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 1; i < FlxGrdMeterReading.Rows.Count; i++)
            {
                if (Convert.ToDouble(FlxGrdMeterReading[i, 3]) > 0 || Convert.ToString(FlxGrdMeterReading[i, 3])!="")
                {
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = TxtLocCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
                    DRow["StartTime"] = Convert.ToString(Convert.ToDateTime(FlxGrdMeterReading[i, 1]).ToString("HH:mm"));
                    DRow["EndTime"] = Convert.ToString(Convert.ToDateTime(FlxGrdMeterReading[i, 2]).ToString("HH:mm"));
                    DRow["TotalMins"] = Convert.ToString(FlxGrdMeterReading[i, 3]);
                    DRow["TotalHours"] = Convert.ToString(FlxGrdMeterReading[i, 4]);
                    DRow["Remarks"] = Convert.ToString(FlxGrdMeterReading[i, 5]);
                    DRow["SlNo"] = Convert.ToInt32(i);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }


            if (Cmbtype.Text == "Consumption")
            {
                DataTable dtD = new DataTable();
                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Opening", typeof(string)));
                DtData1.Columns.Add(new DataColumn("InV", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Out", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Closing", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Consumption", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));

                for (int i = 1; i < c1FlexGrid1.Rows.Count; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["EntryNo"] = TxtLocCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
                    DRow1["Opening"] = Convert.ToString(c1FlexGrid1[i, 1]);
                    DRow1["InV"] = Convert.ToString(c1FlexGrid1[i, 2]);
                    DRow1["Out"] = Convert.ToString(c1FlexGrid1[i, 3]);
                    DRow1["Closing"] = Convert.ToString(c1FlexGrid1[i, 4]);
                    DRow1["Consumption"] = Convert.ToString(c1FlexGrid1[i, 5]);
                    DRow1["SlNo"] = Convert.ToInt32(i);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }



            if (StrAction == "Save")
            {
                _intIncNo = SW.SWGetMaxCode1("Tbl_MeterReading", "IncNo", "LocationCode", TxtLocCode.Text, "AccYear", TxtAccYear.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            }

            dt.Rows.Clear();
            string com = TxtLocCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            dt = BL.MeterReadingDetails(com.ToString(),TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, SWOT_MFG.MdlAuto.StrUserName,Cmbtype.Text, TxtItemCode.Text, TxtLocCode.Text,
            TxtStartTime.Text, TxtEndTime.Text, TxtTotMins.Text, TxtTotHours.Text, TxtStartRead.Text, TxtEndRead.Text, TxtDiff.Text, TxtUnit.Text, Type, TxtEmployeeCode.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate,DtAllocate1);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
               
                ShowRecord = "Cancel";
                FlxGrdMeterReading.Rows.Count = 1;
                FlxGrdMeterReading.Rows.Count = 2;
               // c1FlexGrid1.Clear();
                c1FlexGrid1.Rows.Count = 1;
                c1FlexGrid1.Rows.Count = 2;
                TxtLocCode.Clear();
                TxtLocName.Clear();           
                //TxtItemCode.Clear();
                //TxtItemName.Clear();            
                //TxtStartTime.Clear();
                TxtEndTime.Clear();
                TxtTotMins.Clear();
                TxtTotHours.Clear();
                TxtEntryNo.Clear();
                TxtAccYear.Clear();
                TxtEntryDt.Clear();
                TxtStartRead.Clear();
                TxtEndRead.Clear();
                TxtDiff.Clear();
                TxtUnit.Clear();           
                //Cmbtype.SelectedIndex = -1;
                //Cmbtype.Text = "EB";
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                StartReading();
                DtAllocate.Clear();
                DtAllocate1.Clear();
                DtData.Clear();
                DtData1.Clear();
                DtData.Rows.Clear();
                DtData.Columns.Clear();
                DtData1.Columns.Clear();
                Cmbtype.SelectedIndex = -1;
                TxtItemCode.Clear();
                TxtItemName.Clear();
                txtEmployeeName.Clear();
                SW.SWCntrlsClear(this);
               SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                /// FillGrid();
           
                txtEmployeeName.Text = MdlAuto.StrUserName;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                Count = 0;
                CodeGen();
                StartReading();
                if (Cmbtype.Text == "Diesel")
                {
                    FlxGrdMeterReading.Enabled = true;
                }
                else
                {
                    FlxGrdMeterReading.Enabled = false;
                }
             
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }



        public void DisplayDt(String Type, String DummyNo)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectMacVsChkMap("SelectDt", "", "", DummyNo);

            FlxGrdMeterReading.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdMeterReading.Rows.Add();
                    FlxGrdMeterReading[i + 1, 1] = DT.Rows[0]["StartTime"].ToString();
                    FlxGrdMeterReading[i + 1, 2] = DT.Rows[0]["EndTime"].ToString();
                    FlxGrdMeterReading[i + 1, 3] = DT.Rows[0]["TotalMins"].ToString();
                    FlxGrdMeterReading[i + 1, 4] = DT.Rows[0]["TotalHours"].ToString();
                    FlxGrdMeterReading[i + 1, 5] = DT.Rows[0]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdMeterReading);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (FlxGrdMeterReading.Rows.Count > 0 )
                {
                    TimeCalculation();
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Location Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocCode.Focus();
                    return;
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    if ((SW.ChkRepeatDataThree("Tbl_MeterReading", "ItemCode",TxtItemCode.Text, "MeterType", Cmbtype.Text, "EntryDate", Convert.ToDateTime(TxtEntryDt.Text).ToString("yyyy-MM-dd"))) == false)
                    {
                        MessageBox.Show("The ItemCode  " + TxtItemCode.Text + "  is already Exist", SW.strCompanyName);
                        TxtItemCode.Clear();
                        TxtItemName.Clear();
                        return;
                    }
                }
        

                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Item Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtItemCode.Focus();
                    return;
                }                
               
                                
                else
                {
                    if (SW.ValidateForm(this))
                    {
                     
                        if (Count == 1)
                        {
                            return;
                        
                        }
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
                   SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    ShowRecord = "Cancel";
                    FlxGrdMeterReading.Rows.Count = 1;
                    FlxGrdMeterReading.Rows.Count = 2;
                    c1FlexGrid1.Rows.Count = 1;
                    c1FlexGrid1.Rows.Count = 2;
                    TxtLocCode.Clear();
                    TxtLocName.Clear();                
                    TxtItemCode.Clear();
                    TxtItemName.Clear();                
                    TxtStartTime.Clear();
                    TxtEndTime.Clear();                  
                    TxtEmployeeCode.Clear();
                    txtEmployeeName.Clear();                 
                    TxtEntryNo.Clear();
                    TxtAccYear.Clear();
                    TxtEntryDt.Clear();
                    TxtTotMins.Clear();
                    TxtTotHours.Clear();
                    TxtEntryNo.Clear();
                    TxtAccYear.Clear();
                    TxtEntryDt.Clear();
                    TxtStartRead.Clear();
                    TxtEndRead.Clear();
                    TxtDiff.Clear();
                    TxtUnit.Clear();           
                    StrAction = "Save";
                    Cmbtype.Text = "EB";
                    txtEmployeeName.Text = MdlAuto.StrUserName;
                    TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                    TxtLocName.Focus();
                    ShowRecord = "";
                    //Cmbtype.Text = "General";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    DtAllocate.Clear();
                    DtData.Rows.Clear();
                    DtData.Clear();
                    Count = 0;
                    CodeGen();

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
           
        }
        private void StartReading()
        {
            
            
            
             DataTable dt = new DataTable();


             dt = BL.SelectMeterReading("", TxtItemCode.Text, "", "", "StartReading", Cmbtype.Text);
             if (dt.Rows.Count > 0)
             {
                 TxtStartRead.Text = dt.Rows[0]["StartReading"].ToString();
             }
             else
             {
                 TxtStartRead.Text = "0";
                 TxtStartTime.Text = "0";
             }
             if (dt.Rows.Count > 0)
             {
                 if (dt.Rows[0]["StartReading2"].ToString() != "")
                 {
                     TxtStartTime.Text = dt.Rows[0]["StartReading2"].ToString();
                 }
             }
             else
             {
                 TxtStartTime.Text = "0";
             }





             if (Cmbtype.Text == "Consumption")
             {

                 dt = BL.SelectMeterReading("", TxtItemCode.Text, "", "", "StartReadingCom", Cmbtype.Text);
                 int row = dt.Rows.Count;
                 c1FlexGrid1.Rows.Count = 1;
                 if (row > 0)
                 {
                     for (int i = 0; i < row; i++)
                     {
                         c1FlexGrid1.Rows.Add();
                         c1FlexGrid1[i + 1, 1] = dt.Rows[i]["StartReading"].ToString();
                     }
                 }
                 else
                 {
                     c1FlexGrid1.Rows.Add();
                     c1FlexGrid1[1, 1] = "0";
                 }
             }

            //if (dt.Rows.Count > 0)
            //     {
            //         TxtStartTime.Text = dt.Rows[0]["StartReading"].ToString();
            //     }
            //     else
            //     {
            //         TxtStartTime.Text = "0";
            //     }


             //}
             SW.SWRowHeaderNocomp(c1FlexGrid1);
        }

        private void FillGrid()
        {
            GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectMeterReading("", "", "", "", "Show", "");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_MaintainMachineHd", "ItemCode", selectDtData.Rows[i]["ItemCode"].ToString());
                    GrdType.Rows[i].Cells[4].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                  
                }
            }
            SW.SWRowHeaderNo(GrdType);

        }

        private void showRec()
        {
            GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectMeterReading("", "", "", "", "FillGrid", "");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_MaintainMachineHd", "ItemCode", selectDtData.Rows[i]["ItemCode"].ToString());
                    GrdType.Rows[i].Cells[4].Value = selectDtData.Rows[i]["LocationCode"].ToString();

                }
            }
            SW.SWRowHeaderNo(GrdType);

        }

        private void FillGrid1()
        {
            GrdType.Rows.Clear();
            DataTable selectDtData = new DataTable();
            selectDtData = BL.SelectMeterReading(TxtSProdNo.Text,TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, "Process","");
            if (selectDtData.Rows.Count > 0)
            {
                for (int i = 0; i < selectDtData.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(selectDtData.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = selectDtData.Rows[i]["ItemCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = SW.SWGet_Name("ItemName", "Tbl_MaintainMachineHd", "ItemCode", selectDtData.Rows[i]["ItemCode"].ToString());
                    GrdType.Rows[i].Cells[4].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdType);
        }
        private void FrmLocation_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAccounts", "Parent", "Location", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void FrmLocation_FormClosing(object sender, FormClosingEventArgs e)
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
               SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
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

        private void FrmLocation_KeyPress(object sender, KeyPressEventArgs e)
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
        private void Digit()
        {
            if (TxtStartRead.Text == "") TxtStartRead.Text = "0";
            if (TxtEndRead.Text == "") TxtEndRead.Text = "0";
            if (TxtDiff.Text == "") TxtDiff.Text = "0";
            if (TxtUnit.Text == "") TxtUnit.Text = "0";
            if (TxtTotMins.Text == "") TxtTotMins.Text = "0";
            if (TxtTotHours.Text == "") TxtTotHours.Text = "0";

        }
        public void Diff()
       {
           Digit();
            Double StartReading, EndReading, Diff,EB,uintw;
            Diff = 0; StartReading = 0; EndReading = 0; uintw = 0;

            DataTable SelectUint = new DataTable();
            SelectUint = BL.SelectMeterReading(TxtItemCode.Text, "", "", "", "SelectUnit", "");
            if (SelectUint.Rows.Count > 0)
            {
             //   uintw = Convert.ToDouble(SelectUint.Rows[0]["Unit"].ToString());
                double.TryParse(Convert.ToString(SelectUint.Rows[0]["Unit"]), out uintw);
            }
            else
            {
                uintw = 0;
            }
            if (Cmbtype.Text == "EB")
            {


               // TxtStartRead.Clear();
                //TxtEndRead.Clear();
                //TxtDiff.Clear();
                //TxtUnit.Clear();
                //Math.Ceiling(Diff / 500);
                //uintw = Convert.ToDouble(SW.SWGet_Name("Unit", "Tbl_MaintainMachineHd", "Itemcode", TxtItemCode.Text));

                StartReading = Convert.ToDouble(TxtStartRead.Text);
                EndReading = Convert.ToDouble(TxtEndRead.Text);
                Diff = EndReading - StartReading;
                //TxtDiff.Text =Math.Round(Convert.ToDouble(Diff),2).ToString();
                TxtDiff.Text =Convert.ToDouble(Diff).ToString();
                EB = Convert.ToDouble(TxtDiff.Text) * uintw;
                //TxtUnit.Text = Math.Ceiling((double)EB).ToString();
                TxtUnit.Text = EB.ToString();

            }
           if (Cmbtype.Text=="Diesel")
            {
                StartReading = Convert.ToDouble(TxtStartRead.Text);
                EndReading = Convert.ToDouble(TxtEndRead.Text);
                Diff = EndReading - StartReading;
                //uintw = Convert.ToDouble(SW.SWGet_Name("Unit", "Tbl_MaintainMachineHd", "Itemcode", TxtItemCode.Text));
                //TxtDiff.Text = Math.Round(Convert.ToDouble(Diff),2).ToString();
                ////EB = Diff / 120;
                //EB = Diff * 120;
                //TxtUnit.Text = Math.Ceiling((double)EB).ToString();
                TxtDiff.Text = Convert.ToDouble(Diff).ToString();
                //EB = Diff / 120;
                EB = Diff * uintw;
                TxtUnit.Text = EB.ToString();
            }
            if (Cmbtype.Text == "Compressor")
            {
                StartReading = Convert.ToDouble(TxtStartRead.Text);
                EndReading = Convert.ToDouble(TxtEndRead.Text);
                Diff = EndReading - StartReading;
               // uintw = Convert.ToDouble(SW.SWGet_Name("Unit", "Tbl_MaintainMachineHd", "Itemcode", TxtItemCode.Text));
                //TxtDiff.Text = Math.Round(Convert.ToDouble(Diff),2).ToString();
                TxtDiff.Text = Convert.ToDouble(Diff).ToString();
                TxtUnit.Text = "0";
            }


            if (Cmbtype.Text == "Water")
            {
                StartReading = Convert.ToDouble(TxtStartRead.Text);
                EndReading = Convert.ToDouble(TxtEndRead.Text);
                Diff = EndReading - StartReading;
                //uintw = Convert.ToDouble(SW.SWGet_Name("Unit", "Tbl_MaintainMachineHd", "Itemcode", TxtItemCode.Text));
                //TxtDiff.Text = Math.Round(Convert.ToDouble(Diff), 2).ToString();
                //EB = Convert.ToDouble(TxtDiff.Text) * 1000;
                //TxtUnit.Text = Math.Ceiling((double)EB).ToString();
                TxtDiff.Text = Convert.ToDouble(Diff).ToString();
                EB = Convert.ToDouble(TxtDiff.Text) * uintw;
                TxtUnit.Text = EB.ToString();
            }
            
        }

        private void FrmLocation_Load(object sender, EventArgs e)
        {
            try
            {
                 

               SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");               
                TxtLocCode.Focus();
                txtEmployeeName.Text = MdlAuto.StrUserName;
                TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
               // Cmbtype.Text = "EB";
                SW.SWRowHeaderNoComp(FlxGrdMeterReading);
                SW.SWRowHeaderNoComp(c1FlexGrid1);
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String ProducctionNo, String Type)
        {
            try
            {
                if (Cmbtype.Text == "Diesel Consumption" || Cmbtype.Text=="Consumption" )
                {
                    FlxGrdMeterReading.Visible = false;
                    c1FlexGrid1.Visible = true;
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectMeterReading(ProducctionNo, "", "", "", "SelectDt1", "");
                    int row = dt1.Rows.Count;
                    c1FlexGrid1.Rows.Count = 1;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            c1FlexGrid1.Rows.Add();
                            c1FlexGrid1[i + 1, 1] = dt1.Rows[i]["Opening"].ToString();
                            c1FlexGrid1[i + 1, 2] = dt1.Rows[i]["InValue"].ToString();
                            c1FlexGrid1[i + 1, 3] = dt1.Rows[i]["Out"].ToString();
                            c1FlexGrid1[i + 1, 4] = dt1.Rows[i]["Closing"].ToString();
                            c1FlexGrid1[i + 1, 5] = dt1.Rows[i]["Consumption"].ToString();
                        }
                    }
                }
                else
                {
                    FlxGrdMeterReading.Visible = true;
                    c1FlexGrid1.Visible = false;
                    DataTable dt1 = new DataTable();
                    dt1 = BL.SelectMeterReading(ProducctionNo, "", "", "", "SelectDt", "");
                    int row = dt1.Rows.Count;
                    FlxGrdMeterReading.Rows.Count = 1;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            FlxGrdMeterReading.Rows.Add();
                            FlxGrdMeterReading[i + 1, 1] = dt1.Rows[i]["StartTime"].ToString();
                            FlxGrdMeterReading[i + 1, 2] = dt1.Rows[i]["EndTime"].ToString();
                            FlxGrdMeterReading[i + 1, 3] = dt1.Rows[i]["TotalMins"].ToString();
                            FlxGrdMeterReading[i + 1, 4] = dt1.Rows[i]["TotalHours"].ToString();
                            FlxGrdMeterReading[i + 1, 5] = dt1.Rows[i]["Remarks"].ToString();
                        }
                    }
                    else
                    {
                        FlxGrdMeterReading.Rows.Add();
                        FlxGrdMeterReading[1, 1] = "00:00";
                        FlxGrdMeterReading[1, 2] = "00:00";
                        FlxGrdMeterReading[1, 3] = 0;
                        FlxGrdMeterReading[1, 4] = 0;
                        FlxGrdMeterReading[1, 5] = "";
                    }
                }
                SW.SWRowHeaderNocomp(FlxGrdMeterReading);
                SW.SWRowHeaderNocomp(c1FlexGrid1);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String ProductionNo, String Type)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectMeterReading(ProductionNo,"","", "", "SelectHd","");
                if (dt.Rows.Count > 0)
                {
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                        if (Convert.ToString(dt.Rows[i]["EntryDate"]) == "")
                        {
                            TxtEntryDt.Text = "";
                        }
                        else
                        {
                            TxtEntryDt.Text = (Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy"));
                        }
                        Cmbtype.Text = dt.Rows[i]["MeterType"].ToString();


                        if (Cmbtype.Text == "Compressor")
                        {
                            if (Convert.ToString(dt.Rows[i]["StartTime"]) == "")
                            {
                                TxtStartTime.Text = "";
                            }
                            else
                            {
                                TxtStartTime.Text = dt.Rows[0]["StartTime"].ToString();
                            }
                            if (Convert.ToString(dt.Rows[i]["EndTime"]) == "")
                            {
                                TxtEndTime.Text = "";
                            }
                            else
                            {
                                TxtEndTime.Text = dt.Rows[0]["EndTime"].ToString();
                            }
                            
                        }
                        else
                        {
                            

                            if (Convert.ToString(dt.Rows[i]["StartTime"]) == "")
                            {
                                TxtStartTime.Text = "";
                            }
                            else if(Convert.ToString(dt.Rows[i]["StartTime"])!="00:00")
                            {
                                int val = Convert.ToInt32(dt.Rows[0]["StartTime"]);
                                TimeSpan result = TimeSpan.FromHours(val);

                                TxtStartTime.Text = result.ToString("hh':'mm");
                            }
                            if (Convert.ToString(dt.Rows[i]["EndTime"]) == "")
                            {
                                TxtEndTime.Text = "";
                            }
                            else if (Convert.ToString(dt.Rows[i]["EndTime"]) != "00:00")
                            {
                                int val1 = Convert.ToInt32(dt.Rows[0]["EndTime"]);
                                TimeSpan result1 = TimeSpan.FromHours(val1);

                                TxtEndTime.Text = result1.ToString("hh':'mm");
                                //TxtEndTime.Text = Convert.ToDateTime(dt.Rows[0]["EndTime"]).ToString("HH:mm");
                            }
                        
                        }



                        TxtItemCode.Text = dt.Rows[i]["ItemCode"].ToString();
                        TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_MaintainMachineHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());                     
                        TxtEmployeeCode.Text = dt.Rows[i]["EmployeeCode"].ToString();
                        txtEmployeeName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        if (txtEmployeeName.Text == "")
                        {
                            txtEmployeeName.Text = SW.SWGet_Name("UserName", "Tbl_Logindetails", "EmployeeCode", dt.Rows[i]["EmployeeCode"].ToString());
                        }
                        if (Convert.ToString(dt.Rows[i]["TotMins"]) == "")
                        {
                            TxtTotMins.Text = "";
                        }
                        else
                        {
                            TxtTotMins.Text = dt.Rows[i]["TotMins"].ToString(); 
                        }
                        if (Convert.ToString(dt.Rows[i]["TotHours"]) == "")
                        {
                            TxtTotHours.Text = "";
                        }
                        else
                        {
                            TxtTotHours.Text = dt.Rows[i]["TotHours"].ToString();
                        }
                        if (Convert.ToString(dt.Rows[i]["StartReading"]) == "")
                        {
                            TxtStartRead.Text = "";
                        }
                        else
                        {
                            TxtStartRead.Text = dt.Rows[i]["StartReading"].ToString();
                        }

                        if (Convert.ToString(dt.Rows[i]["EndReading"]) == "")
                        {
                            TxtEndRead.Text = "";
                        }
                        else
                        {
                            TxtEndRead.Text = dt.Rows[i]["EndReading"].ToString();
                        }

                        if (Convert.ToString(dt.Rows[i]["Diff"]) == "")
                        {
                            TxtDiff.Text = "";
                        }
                        else
                        {
                            TxtDiff.Text = dt.Rows[i]["Diff"].ToString();
                        }
                        if (Convert.ToString(dt.Rows[i]["Unit"]) == "")
                        {
                            TxtUnit.Text = "";
                        }
                        else
                        {
                            TxtUnit.Text = dt.Rows[i]["Unit"].ToString();
                        }

                        i += 1;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                       SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                        SW.SWFormButtonStatus(this, StrAction);
                        TxtLocCode.Text = GrdType.CurrentRow.Cells[4].Value.ToString();
                        TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntryNo.Text = sps[0].Substring(Convert.ToInt32(TxtLocCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        TimeCalculation();
                        Diff();
                        tabControl1.SelectedTab = Add;
                      
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 6)
                    {
                       SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                        //FrmLocation_Activated("", e);
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();

                        DtInc = BL.SelectMeterReading(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "","", "", "IncNo","");
                        DtMaxInc = BL.SelectMeterReading(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", "", SWOT_MFG.MdlAuto.StrAccYear,"MaxIncNo","");

                        //if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        //{
                        //    string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        //    string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        //    if (VarInc != VarIncMax)
                        //    {
                        //        MessageBox.Show("Delete not allow", CompanyName);
                        //        return;
                        //    }
                        //}

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectMeterReading(Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"", "", "","Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                CodeGen();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            SW.SWCntrlsClear(this);
                            SW.SWFormButtonStatus(this, "Save");
                            FillGrid();
                        }
                        //}
                        // }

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

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void txtStateName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void txtStateName_Enter(object sender, EventArgs e)
        {


        }

        private void txtStateName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtStateName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtStateName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationCategory_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtLocationCategory_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtLocName, LblF1, 0);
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

        private void TxtLocationCategory_KeyDown(object sender, KeyEventArgs e)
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
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        
                    }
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

        private void TxtLocationCategory_Leave(object sender, EventArgs e)
        {

        }

        private void TxtLocationCategory_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_Validated(object sender, EventArgs e)
        {

        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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

        private void TxtSLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocationCode, LblHelp, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Location");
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

        private void TxtSLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    GrdType.Rows.Clear();
                    DataTable selectDtData = new DataTable();
                    selectDtData = BL.SelectLocation(TxtSLocationCode.Text, "Select");
                    if (selectDtData.Rows.Count > 0)
                    {
                        for (int i = 0; i < selectDtData.Rows.Count; i++)
                        {
                            GrdType.Rows.Add();
                            GrdType.Rows[i].Cells[0].Value = selectDtData.Rows[i]["LocationCode"].ToString();
                            GrdType.Rows[i].Cells[1].Value = selectDtData.Rows[i]["LocationName"].ToString();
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

        private void TxtShortName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtShortName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtShortName_Validated(object sender, EventArgs e)
        {

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Add")
                {
                    if (StrAction != "Update")
                    {
                       SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                        BtnSubmit.Text = "&Submit";
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        SW.SWCntrlsClear(this);
                        CodeGen();
                        txtEmployeeName.Text = MdlAuto.StrUserName;
                        TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                        Cmbtype.Text = "EB";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

                    }
                }
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    CodeGen();
                    txtEmployeeName.Text = MdlAuto.StrUserName;
                    TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                    }

                    Cmbtype.Text = "EB";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                       SW.SetFunctionalrights("Maintenance", "Meter Reading Details");
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWCntrlsClear(this);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        CodeGen();
                        txtEmployeeName.Text = MdlAuto.StrUserName;
                        TxtEmployeeCode.Text = MdlAuto.StrLoginEmployeeCode;
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);

                        }
                  
                        //Cmbtype.Text = "General";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);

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

        private void TxtMail_Validated(object sender, EventArgs e)
        {

        }

        private void TxtOffph_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtMobileNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPincode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPricePanelNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtPricePanelNo_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtPricePanelNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void CmbLocationtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbGst_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void txtGst_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.KeyChar = Char.ToUpper(e.KeyChar);
        }

        private void TxtStartTime_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void TxtStartTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (Cmbtype.Text == "Diesel")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        SW.SWNumeric(TxtStartTime.Text, e);
                    }

                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWTime(keyascii, TxtStartTime);
                    //    }
                    //    else
                    //    {
                    //        e.Handled = true;
                    //    }
                    //}
                    //else
                    //{
                    //    e.Handled = false;
                    //}
                }
                else if (Cmbtype.Text == "EB")
                {
                    e.Handled = true;
                }
                else
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        SW.SWNumeric(TxtStartTime.Text, e);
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

        private void TxtEndTime_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (Cmbtype.Text == "Diesel")
                {
                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWTime(keyascii, TxtEndTime);
                    //    }
                    //    else
                    //    {
                    //        e.Handled = true;
                    //    }
                    //}
                    //else
                    //{
                    //    e.Handled = false;
                    //}

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        SW.SWNumeric(TxtStartTime.Text, e);
                    }


                }
                else if (Cmbtype.Text == "EB")
                {
                    e.Handled = true;
                }
                else
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        SW.SWNumeric(TxtEndTime.Text, e);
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

        private void TxtEndTime_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtStartTime.Text != "")
                {
                    if (TxtEndTime.Text != "")
                    {


                        //if (Cmbtype.Text == "Diesel")
                        //{

                        //    if (TxtEndTime.Text.Length == 5)
                        //    {
                        //        TimeSpan TS;
                        //        DateTime DT1 = Convert.ToDateTime(TxtStartTime.Text);
                        //        DateTime DT2 = Convert.ToDateTime(TxtEndTime.Text);
                        //        TS = DT2 - DT1;

                        //    }
                        //    if (Convert.ToDateTime(TxtEndTime.Text) < Convert.ToDateTime(TxtStartTime.Text))
                        //    {
                        //        MessageBox.Show("End Time Should Not Be Lesthen Start Time", CompanyName);
                        //        TxtEndTime.Clear();
                        //        TxtEndTime.Focus();
                        //    }
                        //}


                        if (TxtEndTime.Text != "0" && TxtStartTime.Text !="0")
                        {

                            if (Convert.ToDouble(TxtEndTime.Text) < Convert.ToDouble(TxtStartTime.Text))
                            {
                                MessageBox.Show("End Reading Should Not Be Lesthen Start Reading", CompanyName);
                                TxtEndTime.Clear();
                                TxtEndTime.Focus();
                                //return;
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

        private void TxtMacName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtMacName_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("Machine");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMacName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                       
                    }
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

        private void TxtBinNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                    Callsearch("BinNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtBinNo_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("BinNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperatorName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtOperatorName_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("Operation");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOperatorName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                       
                    }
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

        private void txtEmployeeName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void txtEmployeeName_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtEmployeeName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtSProdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtSProdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter2");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSReItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter4");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSBinNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Filter3");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MeterItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtSReItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter4");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtSBinNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    Callsearch("MeterItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                    FrmV.ShowDialog(this);
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("MeterItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSReItemCode_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("MeterItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSBinNo_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("Filter3");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("MeterItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSProdNo_TextChanged(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void TxtSJobCardNo_TextChanged(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void TxtSReItemCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void TxtSBinNo_TextChanged(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void TxtSItemCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //FillGrid1();
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            //FillGrid1();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtSProdNo.Clear();           
            TxtSItemCode.Clear();
            TxtSItemName.Clear();         
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
            FillGrid();
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
           
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
           
            
        }

        private void TxtRwQty_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void TxtPrdQty_KeyPress(object sender, KeyPressEventArgs e)
       {
          
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtRejQty.Text), e);
        }

        private void TxtPrdQty_TextChanged(object sender, EventArgs e)
        {
         
        }

        private void TxtAccQty_TextChanged(object sender, EventArgs e)
        {
           
            
        }

        private void TxtRwQty_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtAccQty_Validated(object sender, EventArgs e)
        {

            //if (TxtAccQty.Text != "")
            //{


            //    if (TxtPrdQty.Text != "")
            //    {
            //        if (TxtAccQty.Text != "")
            //        {
            //            if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
            //            {
            //                TxtRejQty.Text = Math.Round((Convert.ToDouble(TxtPrdQty.Text) - Convert.ToDouble(TxtAccQty.Text)), 2).ToString();
            //                // TxtRwQty.Text = Math.Round((Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRejQty.Text)), 2).ToString();
            //            }

            //        }

            //    }

            //}
         
        }

        private void TxtRejQty_Validated(object sender, EventArgs e)
        {
            //Digit();
            //if (TxtRejQty.Text != "")
            //{

            //    if (TxtPrdQty.Text != "")
            //    {
            //        if (TxtAccQty.Text != "")
            //        {
            //            if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtPrdQty.Text))
            //            {

            //                TxtRwQty.Text = Math.Round((Convert.ToDouble(TxtAccQty.Text) - Convert.ToDouble(TxtRejQty.Text)), 2).ToString();
            //            }

            //        }

            //    }
            //}
            //if (Convert.ToDouble(TxtRejQty.Text) > 0)
            //{
            //    TxtRejQty.BackColor = Color.Red;
            //}
        }

        private void TxtRejQty_TextChanged(object sender, EventArgs e)
        {
            //Digit();
            //if (TxtAccQty.Text != "" && TxtRejQty.Text != "")
            //{
            //    if (Convert.ToDouble(TxtAccQty.Text) < Convert.ToDouble(TxtRejQty.Text))
            //    {
            //        MessageBox.Show("Acc Qty Should Not Gtreater than Rej Qty");
            //        TxtRejQty.Text = "0";
            //        return;
            //    }
            //}
        }

        private void TxtAccQty_Leave(object sender, EventArgs e)
        {
           
          
        }

        private void TxtRejQty_Leave(object sender, EventArgs e)
        {
        }

        private void TxtEndTime_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void TxtEndTime_Leave(object sender, EventArgs e)
        {
            //if (Cmbtype.Text == "Diesel")
            //{
            //    DateTime startDate = Convert.ToDateTime(TxtStartTime.Text);
            //    DateTime endDate = Convert.ToDateTime(TxtEndTime.Text);               
            //    TimeSpan difference = endDate.Subtract(startDate);
            //    double minutes = difference.TotalMinutes;               
            //    TxtTotMins.Text = minutes.ToString();               
            //    TxtTotHours.Text = difference.ToString();
            //}


            //if (Cmbtype.Text == "Compressor")
            //{
            //   double  StartReading = Convert.ToDouble(TxtStartTime.Text);
            //   double EndReading = Convert.ToDouble(TxtEndTime.Text);
            //   double Diff = EndReading - StartReading;
            //   TxtTotMins.Text = Convert.ToDouble(Diff).ToString();
            //}


            double StartReading = Convert.ToDouble(TxtStartTime.Text);
            double EndReading = Convert.ToDouble(TxtEndTime.Text);
            double Diff = EndReading - StartReading;
            TxtTotMins.Text = Convert.ToDouble(Diff).ToString();

        }

        private void RdoScanningProcess_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtBinNo_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtProdDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtEntryDt);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP10_Leave(object sender, EventArgs e)
        {

        }

        private void TxtProdDt_Leave(object sender, EventArgs e)
        {
          
        }

        private void DTP10_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void TxtProdDt_Enter(object sender, EventArgs e)
        {
         
        }

        private void DTP10_ValueChanged_1(object sender, EventArgs e)
        {
            TxtEntryDt.Text = Convert.ToDateTime(DTP10.Text).ToString("dd/MM/yyyy");
        }

        private void TxtAccQty_KeyDown(object sender, KeyEventArgs e)
        {
            
        }
        private void groupBox5_Leave(object sender, EventArgs e)
        {

        }

        private void TxtRejQty_Click(object sender, EventArgs e)
        {
            
        }


    

        private void BtnPopUpClose_Click(object sender, EventArgs e)
        {
         
            groupBox1.Visible = true;
            groupBox6.Visible = true;
            groupBox1.BringToFront();
            groupBox6.BringToFront();
        }

        private void TxtBinNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtBinNo_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (Cmbtype.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("AssertCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);

                    }
                }
                else
                {
                    MessageBox.Show("Select Type", SW.strCompanyName);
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (Cmbtype.Text != "")
                    {
                        if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                        {
                            int keyCode = (int)Keys.F1;
                            if ((int)e.KeyCode == keyCode)
                            {
                                Callsearch("AssertCode");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                                FrmV.ShowDialog(this);

                            }
                            else
                            {
                                e.SuppressKeyPress = false;
                                e.Handled = true;
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Type", SW.strCompanyName);
                    }
                    //e.Handled = true;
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (Cmbtype.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("AssertCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                            FrmV.ShowDialog(this);
                            e.Handled = true;

                        }
                    }
                    else
                    {
                        MessageBox.Show("Select Type", SW.strCompanyName);
                    }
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

        private void Cmbtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbtype.Text != "")
            {
                if (Cmbtype.Text == "EB")
                {
                   
                    TxtStartTime.Clear();
                    TxtEndTime.Clear();
                    TxtTotMins.Enabled = true;
                    TxtTotHours.Enabled = true;
                    TxtStartTime.Enabled = false;
                    TxtEndTime.Enabled = false;                 
                    TxtEndRead.Clear();
                    TxtTotHours.Clear();
                    TxtTotMins.Clear();
                    TxtUnit.Clear();
                    TxtDiff.Clear();
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                    TxtStartRead.Clear();
                    Digit();
                    TxtItemCode.Text = "GN001";
                    TxtItemName.Text = "EB";
                    StartReading();



                }
                else
                {
                   TxtStartTime.Clear();
                   TxtEndTime.Clear();
                   TxtTotMins.Enabled = false;
                   TxtTotHours.Enabled = false;
                   TxtStartTime.Enabled = true;
                    TxtEndTime.Enabled = true;                    
                    TxtTotMins.Clear();
                    TxtTotHours.Clear();
                    TxtEndRead.Clear();
                    TxtTotHours.Clear();
                    TxtTotMins.Clear();
                    TxtUnit.Clear();
                    TxtDiff.Clear();
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                    TxtStartRead.Clear();
                    Digit();
                    TxtItemCode.Text = "";
                    TxtItemName.Text = "";
                }

                if (Cmbtype.Text == "Diesel")
                {
                    FlxGrdMeterReading.Enabled = true;
                }
                else
                {
                    FlxGrdMeterReading.Enabled = false;
                }
                if (Cmbtype.Text == "Consumption")
                {
                    c1FlexGrid1.Visible = true;
                    FlxGrdMeterReading.Visible = false;
                    TxtStartRead.Enabled = false;
                    TxtEndRead.Enabled = false;
                }
                else
                {

                    c1FlexGrid1.Visible = false;
                    FlxGrdMeterReading.Visible = true;
                    TxtStartRead.Enabled = true;
                    TxtEndRead.Enabled = true;
                }



                if (Cmbtype.Text == "Compressor")
                {
                    TxtTotMins.Enabled = true;
                    TxtTotHours.Enabled = true;
                    TxtStartTime.Enabled = true;
                    TxtEndTime.Enabled = true;    
                }
                else
                {
                    TxtTotMins.Enabled = false;
                    TxtTotHours.Enabled = false;
                    TxtStartTime.Enabled = false;
                    TxtEndTime.Enabled = false;   

                }

            }
        }

        private void TxtTotMins_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(Convert.ToString(TxtTotMins.Text), e);       

        }

        private void TxtTotHours_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtTotHours.Text), e);      
        }

        private void TxtTotMins_TextChanged(object sender, EventArgs e)
       
        {
           Digit();
           if (Cmbtype.Text == "EB")
           {
               TimeSpan result = TimeSpan.FromMinutes(Convert.ToInt32(TxtTotMins.Text));
               var hours = (int)result.TotalHours;
               var minutes = result.Minutes;
               var time = string.Format("{0} : {1}", hours, minutes);
               TxtTotHours.Text = time.ToString();
           }
         
                
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            
        }

        private void TxtTotMins_Validated(object sender, EventArgs e)
        {
         
        }

        private void button2_Click(object sender, EventArgs e)
        {
            TxtSProdNo.Clear();
            TxtSItemCode.Clear();
            TxtSItemName.Clear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSProdNo.Clear();
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                showRec();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEndRead_TextChanged(object sender, EventArgs e)
        {

            Digit();     
            
            Diff();
          
        }

        private void TxtDiff_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtDiff.Text), e);       
        }

        private void TxtStartRead_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtStartRead.Text), e);       
        }

        private void TxtEndRead_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtEndRead.Text), e);       
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtUnit.Text), e);       
        }

        private void TxtStartRead_TextChanged(object sender, EventArgs e)
        {
            if (TxtStartRead.Text == "" || TxtStartRead.Text == "0")
            {
                TxtEndRead.ReadOnly = true;                
            }
            else
            {
                TxtEndRead.ReadOnly=false;
            }
        }

        private void TxtEndRead_Validated(object sender, EventArgs e)
        {
            //Digit();
            //Diff();
            try
            {
                if (TxtStartRead.Text != "0")
                {
                    if (TxtEndRead.Text != "0")
                    {
                       
                        if (Convert.ToDouble(TxtEndRead.Text) < Convert.ToDouble(TxtStartRead.Text))
                        {
                            MessageBox.Show("End Reading Should Not Be Lesthen Start Reading", CompanyName);
                            TxtEndRead.Clear();
                            TxtEndRead.Focus();
                            //return;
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

        private void FlxGrdMeterReading_KeyPress(object sender, KeyPressEventArgs e)
        {
            //int keyascii = 0;
            //keyascii = Convert.ToInt32(e.KeyChar);
            //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //{
            //    if (SW.SWDateChar(keyascii) != 0)
            //    {
            //        e.Handled = true;
            //       // SW.SWTime(keyascii, textBox1);
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //    }
            //}
            //else
            //{
            //    e.Handled = false;
            //}

            //TimeCalculation();
        }

        private void FlxGrdMeterReading_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            //FlxGrdMeterReading.Cols[1].Editor = this.textBox1;
            //FlxGrdMeterReading.Cols[2].Editor = this.textBox2;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWTime(keyascii, textBox1);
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

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {

            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWTime(keyascii, textBox2);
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

        private void textBox2_Validated(object sender, EventArgs e)
        {
            if (textBox2.Text.Length == 5)
            {
                TimeSpan TS;
                DateTime DT1 = Convert.ToDateTime(textBox1.Text);
                DateTime DT2 = Convert.ToDateTime(textBox2.Text);
                TS = DT2 - DT1;

            }
            if (Convert.ToDateTime(textBox2.Text) < Convert.ToDateTime(textBox1.Text))
            {
                MessageBox.Show("End Time Should Not Be Lesthen Start Time", CompanyName);

            }
        }

        private void textBox1_Leave(object sender, EventArgs e)
        {
            TimeCalculation();
        }

        private void textBox2_Leave(object sender, EventArgs e)
        {
            TimeCalculation();
        }



        private void TimeCalculation()
        {

            for (int i = 1; i < FlxGrdMeterReading.Rows.Count; i++)
            {
                int aa = Convert.ToString(FlxGrdMeterReading[i, 1]).Length;
                int bb = Convert.ToString(FlxGrdMeterReading[i, 2]).Length;

                if ((Convert.ToString(FlxGrdMeterReading[i, 1]).Length == 13 || Convert.ToString(FlxGrdMeterReading[i, 1]).Length == 21||Convert.ToString(FlxGrdMeterReading[i, 1]).Length == 19 || Convert.ToString(FlxGrdMeterReading[i, 1]).Length == 22) && (Convert.ToString(FlxGrdMeterReading[i, 2]).Length == 13 || Convert.ToString(FlxGrdMeterReading[i, 2]).Length == 19) ||  Convert.ToString(FlxGrdMeterReading[i, 1]).Length == 21 || Convert.ToString(FlxGrdMeterReading[i, 1]).Length == 22)
                {
                    //DateTime startDate = Convert.ToDateTime(textBox1.Text);
                    //DateTime endDate = Convert.ToDateTime(textBox2.Text);
                    //TimeSpan difference = endDate.Subtract(startDate);
                    //double minutes = difference.TotalMinutes;
                    //FlxGrdMeterReading[i , 3] = minutes.ToString();
                    //FlxGrdMeterReading[i , 4] = difference.ToString();

                    DateTime startDate = Convert.ToDateTime(FlxGrdMeterReading[i, 1]);
                    DateTime endDate = Convert.ToDateTime(FlxGrdMeterReading[i, 2]);
                    TimeSpan difference = endDate.Subtract(startDate);
                    double minutes = difference.TotalMinutes;
                    FlxGrdMeterReading[i , 3] = minutes.ToString();
                    FlxGrdMeterReading[i , 4] = difference.ToString();

                    
                }
            }
        
        }

        private void FlxGrdMeterReading_Leave(object sender, EventArgs e)
        {
            TimeCalculation();
        }

        private void FlxGrdMeterReading_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            TimeCalculation();
        }

        private void FlxGrdMeterReading_Validated(object sender, EventArgs e)
        {
            TimeCalculation();
        }

        private void FlxGrdMeterReading_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdMeterReading.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdMeterReading);
                    SW.SWRowHeaderNocomp(FlxGrdMeterReading);
                }
            }
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlxGrdMeterReading.RowSel;
                int Col = FlxGrdMeterReading.ColSel;

                FlxGrdMeterReading.Clear(ClearFlags.Content, Row, Col);

            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdMeterReading);
                SW.SWRowHeaderNocomp(FlxGrdMeterReading);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdMeterReading, FlxGrdMeterReading.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxGrdMeterReading);
            //}
        }

        private void Cmbtype_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void c1FlexGrid1_LeaveCell(object sender, EventArgs e)
        {
            //if (ShowRecord != "Cancel")
            //{
            //    int row = c1FlexGrid1.Row;
            //    c1FlexGrid1[row, 3] = (Convert.ToDouble(c1FlexGrid1[row, 1]) + Convert.ToDouble(c1FlexGrid1[row, 2]));
            //    c1FlexGrid1[row, 5] = (Convert.ToDouble(c1FlexGrid1[row, 3]) - Convert.ToDouble(c1FlexGrid1[row, 4]));
            //    //c1FlexGrid1[row, 4] = ((Convert.ToDouble(c1FlexGrid1[row, 1]) + Convert.ToDouble(c1FlexGrid1[row, 2])) - (Convert.ToDouble(c1FlexGrid1[row, 3])));
            //}
            validate();
        }

        private void c1FlexGrid1_Validated(object sender, EventArgs e)
        {
            //if (ShowRecord != "Cancel")
            //{
            //    int row = c1FlexGrid1.Row;
            //    c1FlexGrid1[row, 3] = (Convert.ToDouble(c1FlexGrid1[row, 1]) + Convert.ToDouble(c1FlexGrid1[row, 2]));
            //    c1FlexGrid1[row, 5] = (Convert.ToDouble(c1FlexGrid1[row, 3]) - Convert.ToDouble(c1FlexGrid1[row, 4]));
            //}
            validate();
        }
        public void validate()
        {
            if (c1FlexGrid1.Rows.Count > 1)
            {
                for (int i = 0; i < c1FlexGrid1.Rows.Count - 1; i++)
                {
                    c1FlexGrid1[i + 1, 3] = (Convert.ToDouble(c1FlexGrid1[i + 1, 1]) + Convert.ToDouble(c1FlexGrid1[i + 1, 2]));
                    c1FlexGrid1[i + 1, 5] = (Convert.ToDouble(c1FlexGrid1[i + 1, 3]) - Convert.ToDouble(c1FlexGrid1[i + 1, 4]));
                }
            }
        }

        private void txtEmployeeName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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

        private void txtEmployeeName_Enter(object sender, EventArgs e)
        {
            label17.Visible = true;
        }

        private void txtEmployeeName_KeyDown_1(object sender, KeyEventArgs e)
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
                            Callsearch("Employee");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtEmployeeName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MeterReadingDetails");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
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

        private void txtEmployeeName_Leave(object sender, EventArgs e)
        {
            label17.Visible = false;
        }

        private void GrdType_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {
            FillGrid1();
        }

    }
}
