using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FoodDeduction : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BlayerObj = new Blayer();
        DataTable DtDetail = new DataTable();
        String StrAction, StrErrorResult;
        public FoodDeduction()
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

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void FrmOTConfirmation_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("HR", "Food Deduction");
            e.Cancel = true;
            BtnCancel_Click("Cancel", e);
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmOTConfirmation_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void FrmOTConfirmation_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("HR", "Food Deduction");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWFormColor(this);


  // Grid basic settings
    FlxGrdSalaryProcess.Rows.Count = 1;
    FlxGrdSalaryProcess.Cols.Count = 4;

    FlxGrdSalaryProcess.AllowEditing = true;
    FlxGrdSalaryProcess.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Cell;

    // Column Headers
    FlxGrdSalaryProcess[0, 0] = "SLNo";
    FlxGrdSalaryProcess[0, 1] = "EMPLOYEE CODE";
    FlxGrdSalaryProcess[0, 2] = "EMPLOYEE NAME";
    FlxGrdSalaryProcess[0, 3] = "FOOD DEDUCTION";

    // Column Width
    FlxGrdSalaryProcess.Cols[0].Width = 60;
    FlxGrdSalaryProcess.Cols[1].Width = 120;
    FlxGrdSalaryProcess.Cols[2].Width = 200;
    FlxGrdSalaryProcess.Cols[3].Width = 120;

    // Checkbox column setup
    FlxGrdSalaryProcess.Cols[3].DataType = typeof(bool);
    FlxGrdSalaryProcess.Cols[3].AllowEditing = true;
    FlxGrdSalaryProcess.Cols[3].TextAlign = 
        C1.Win.C1FlexGrid.TextAlignEnum.CenterCenter;



        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Location":
                        SW.SWComSearch("select Distinct a.WorkingLocation,b.LocationName from Tbl_EmployeeMaster a,Tbl_Location b where b.LocationCode=a.WorkingLocation", "Location", "a.WorkingLocation", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            //if (TxtLocationCode.Text == "")
            //{
            //    MessageBox.Show("Select the location", SW.strCompanyName);
            //    return;
            //}
            //if (TxtDate.Text == "")
            //{
            //    MessageBox.Show("Select the Date", SW.strCompanyName);
            //    return;
            //}
            //FlxGrdSalaryProcess.Rows.Count = 1;
            //DataTable dt = new DataTable();
            //dt = BlayerObj.SelectFoodDeduction(TxtLocationCode.Text, TxtDate.Text, MdlAuto.StrAccYear, "Process");
            //if (dt.Rows.Count > 0)
            //{
            //    for (int count = 1; count <= dt.Rows.Count; count++)
            //    {
            //        FlxGrdSalaryProcess.Rows.Add();
            //        FlxGrdSalaryProcess[count, 1] = dt.Rows[count - 1]["EmployeeCode"].ToString();
            //        FlxGrdSalaryProcess[count, 2] = dt.Rows[count - 1]["EmployeeName"].ToString();


            //        String FoodDect = Convert.ToString(FlxGrdSalaryProcess[count, 3]);
            //        String ChkApproved;
            //        if (FoodDect == "True")
            //        {
            //            ChkApproved = "1";
            //        }
            //        else
            //        {
            //            ChkApproved = "0";
            //        }


            //        //FlxGrdSalaryProcess[count, 3] = dt.Rows[count - 1]["ShiftName"].ToString();
            //        //if (Convert.ToString(dt.Rows[count - 1]["OTHours"]) == "")
            //        //{
            //        //    FlxGrdSalaryProcess[count, 4] = Convert.ToString(new TimeSpan(00, 00, 00));
            //        //}
            //        //else
            //        //{
            //        //    FlxGrdSalaryProcess[count, 4] = dt.Rows[count - 1]["OTHours"].ToString();
            //        //}
            //        //FlxGrdSalaryProcess[count, 5] =Convert.ToString(new TimeSpan(00, 00, 00));
            //        //FlxGrdSalaryProcess[count, 6] =Convert.ToString( new TimeSpan(00, 00, 00));
            //        //FlxGrdSalaryProcess[count, 7] = Convert.ToString(new TimeSpan(00, 00, 00));
            //        //FlxGrdSalaryProcess[count, 8] = "0.00";
            //        //FlxGrdSalaryProcess[count, 9] = 0;
            //    }
            //    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
            //   // Total();
            //}

  if (TxtLocationCode.Text == "")
    {
        MessageBox.Show("Select the location", SW.strCompanyName);
        return;
    }

    if (TxtDate.Text == "")
    {
        MessageBox.Show("Select the Date", SW.strCompanyName);
        return;
    }

    FlxGrdSalaryProcess.Rows.Count = 1;

    DataTable dt = BlayerObj.SelectFoodDeduction( TxtLocationCode.Text,TxtDate.Text, MdlAuto.StrAccYear, "Process");

    if (dt.Rows.Count > 0)
    {
        for (int i = 0; i < dt.Rows.Count; i++)
        {
            FlxGrdSalaryProcess.Rows.Add();

            int row = i + 1;

            FlxGrdSalaryProcess[row, 0] = row; // SL No
            FlxGrdSalaryProcess[row, 1] = dt.Rows[i]["EmployeeCode"].ToString();
            FlxGrdSalaryProcess[row, 2] = dt.Rows[i]["EmployeeName"].ToString();

            // FOOD DEDUCTION checkbox (default unchecked)
            FlxGrdSalaryProcess[row, 3] = false;
        }
    }

    SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);


        }

        private void dpkAttendanceDate_ValueChanged(object sender, EventArgs e)
        {
            TxtDate.Text = Convert.ToDateTime(dpkAttendanceDate.Text).ToString("dd/MM/yyyy");
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FoodDeduction");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FoodDeduction");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FoodDeduction");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                BtnSubmit.Enabled = true;
                SW.SetFunctionalrights("HR", "Food Deduction");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                TxtLocationCode.Enabled = true;
                dpkAttendanceDate.Enabled = true;
                TxtLocationCode.Clear();
                TxtDate.Clear();
                FlxGrdSalaryProcess.Rows.Count = 1;
                TxtLocationCode.Focus();
            }
        }

        private void FlxGrdSalaryProcess_LeaveEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {

        }

        private void FlxGrdSalaryProcess_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
           // Total();
        }

        private void Total()
        {
            int  Hours=0,Minute=0;
            DateTime Time;
            double TiffinAllowance = 0.00;
            for (int count = 1; count < FlxGrdSalaryProcess.Rows.Count; count++)
            {
                string T1 = Convert.ToString(FlxGrdSalaryProcess[count, 4]);
                string T2 = Convert.ToString(FlxGrdSalaryProcess[count, 5]);
                DateTime t1 = DateTime.Parse(T1);
                DateTime t2 = DateTime.Parse(T2);
                DateTime t3 = t1.Add(t2.TimeOfDay);
                FlxGrdSalaryProcess[count, 6] =Convert.ToString(t3.ToLongTimeString());
                FlxGrdSalaryProcess[count, 7] =Convert.ToString(t3.ToLongTimeString());

                Time = Convert.ToDateTime(FlxGrdSalaryProcess[count, 7]);
            //    Time = Convert.ToString(FlxGrdSalaryProcess[count, 7]).Substring(11, 2);
                Hours = Time.Hour;
                Minute = Time.Minute;
                if (Convert.ToDateTime(TxtDate.Text).ToString("dddd").ToLower() != "saturday" && Convert.ToDateTime(TxtDate.Text).ToString("dddd").ToLower() != "sunday")
                {
                    if (Hours >= 3 && Hours < 5)
                    {
                        TiffinAllowance = 10.00;
                    }
                    else if (Hours >= 5 && Hours < 8)
                    {
                        TiffinAllowance = 20.00;
                    }
                    else if (Hours >= 8 && Hours < 10)
                    {
                        TiffinAllowance = 35.00;
                    }
                    else if (Hours >= 10)
                    {
                        TiffinAllowance = 50.00;
                    }
                }
                else if (Convert.ToDateTime(TxtDate.Text).ToString("dddd").ToLower() == "saturday" || Convert.ToDateTime(TxtDate.Text).ToString("dddd").ToLower() == "sunday")
                {
                    if (Hours >= 3 && Hours < 5)
                    {
                        TiffinAllowance = 20.00;
                    }
                    else if (Hours >= 5 && Hours < 8)
                    {
                        TiffinAllowance = 20.00;
                    }
                    else if (Hours >= 8 && Hours < 10)
                    {
                        TiffinAllowance = 35.00;
                    }
                    else if (Hours >= 10)
                    {
                        TiffinAllowance = 50.00;
                    }
                }
                FlxGrdSalaryProcess[count, 8] = TiffinAllowance;
                TiffinAllowance = 0.00;
                FlxGrdSalaryProcess[count, 9] = (Hours*60)+Minute;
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
                    if (SW.SWFlxGridValidate(FlxGrdSalaryProcess))
                    {
                      //  Total();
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
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertAttandanceEntry(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertAttandanceEntry(StrFlagtype);
            }
        }

        private void InsertAttandanceEntry(String Type)
        {
              if (TxtDate.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_FoodDeduction", "FDDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "LocationCode", TxtLocationCode.Text) == false)
                    {
                        MessageBox.Show("Date already exist");
                        TxtDate.Text = "";
                        return;
                    }
                }
            }

            DataTable dt = new DataTable();
            DataTable dtData = new DataTable();
            DataTable dtallowcate = new DataTable();
            DataRow DtRow = null;

            dtData.Columns.Add(new DataColumn("FDDate", typeof(String)));
            dtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("EmployeeCode", typeof(String)));
            dtData.Columns.Add(new DataColumn("EmployeeName", typeof(String)));
            dtData.Columns.Add(new DataColumn("FoodDeduction", typeof(String)));
          
           // dtData.Columns.Add(new DataColumn("OTType", typeof(String)));
            //dtData.Columns.Add(new DataColumn("TotalOTHours", typeof(String)));
            //dtData.Columns.Add(new DataColumn("ApprovedOTHours", typeof(String)));
            //dtData.Columns.Add(new DataColumn("FoodAllowance", typeof(String)));
            //dtData.Columns.Add(new DataColumn("OTMin", typeof(String)));
            dtData.Columns.Add(new DataColumn("AccYear", typeof(String)));
            dtData.Columns.Add(new DataColumn("UserId", typeof(String)));
            dtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            String EntryDate = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            //for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            //{
            //    DtRow = dtData.NewRow();
            //    DtRow["OTDate"] = TxtDate.Text;
            //    DtRow["LocationCode"] = TxtLocationCode.Text;
            //    DtRow["EmployeeCode"] = FlxGrdSalaryProcess[i, 1];
            //    DtRow["EmployeeName"] = FlxGrdSalaryProcess[i, 2];
            //    //DtRow["OTType"] = FlxGrdSalaryProcess[i, 5];
            //    //DtRow["TotalOTHours"] = FlxGrdSalaryProcess[i, 6];
            //    //DtRow["ApprovedOTHours"] = FlxGrdSalaryProcess[i, 7];
            //    //DtRow["FoodAllowance"] = FlxGrdSalaryProcess[i, 8];
            //    //DtRow["OTMin"] = FlxGrdSalaryProcess[i, 9];
            //    //DtRow["AccYear"] = MdlAuto.StrAccYear;

            //    String Approved = Convert.ToString(FlxGrdSalaryProcess[i, 3]);
            //    String ChkApproved;
            //    if (Approved == "True")
            //    {
            //        ChkApproved = "1";
            //    }
            //    else
            //    {
            //        ChkApproved = "0";
            //    }

            //    DtRow["FoodDeduction"] = FlxGrdSalaryProcess[i, 3];

            //    DtRow["SlNo"] = i;
            //    DtRow["UserId"] = MdlAuto.StrUserName;
            //    dtData.Rows.Add(DtRow);
            //    dtallowcate = dtData;
            //}

            for (int i = 1; i < FlxGrdSalaryProcess.Rows.Count; i++)
            {
                 DtRow = dtData.NewRow();

                DtRow["FDDate"] = TxtDate.Text;
                DtRow["LocationCode"] = TxtLocationCode.Text;
                DtRow["EmployeeCode"] = FlxGrdSalaryProcess[i, 1].ToString();
                DtRow["EmployeeName"] = FlxGrdSalaryProcess[i, 2].ToString();

                int foodDeduction = 0;

                if (FlxGrdSalaryProcess[i, 3] != null &&
                    Convert.ToBoolean(FlxGrdSalaryProcess[i, 3]) == true)
                {
                    foodDeduction = 1;
                }
                else
                {
                    foodDeduction = 0;
                }

                DtRow["FoodDeduction"] = foodDeduction;
                DtRow["AccYear"] = MdlAuto.StrAccYear;

                DtRow["SlNo"] = i;
                DtRow["UserId"] = MdlAuto.StrUserName;

                dtData.Rows.Add(DtRow);
                dtallowcate = dtData;
            }




            dt = BlayerObj.InsertFoodDeduction(dtallowcate, Type, TxtDate.Text);

            StrErrorResult = BlayerObj.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                BtnSubmit.Enabled = true;
                SW.SetFunctionalrights("HR", "Food Deduction");
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxGrdSalaryProcess.Rows.Count=1;
                TxtLocationCode.Enabled = true;
                dpkAttendanceDate.Enabled = true;
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            txtsDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("");
        }

        private void FillGrid(string Type)
        {
             DataTable dt = new DataTable();
             if (Type == "")
             {
                 dt = BlayerObj.SelectFoodDeduction(TxtLocationCode.Text, txtsDate.Text, MdlAuto.StrAccYear, "Fill");
             }
             else
             {
                 dt = BlayerObj.SelectFoodDeduction(TxtLocationCode.Text, txtsDate.Text, MdlAuto.StrAccYear, "TextChanged");
             }
             FlxSOTConfirmation.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int count = 1; count <= dt.Rows.Count; count++)
                {
                    FlxSOTConfirmation.Rows.Add();
                    FlxSOTConfirmation[count, 1] = dt.Rows[count - 1]["LocationCode"].ToString();
                    FlxSOTConfirmation[count, 2] = dt.Rows[count - 1]["LocationName"].ToString();
                    FlxSOTConfirmation[count, 3] = Convert.ToDateTime(dt.Rows[count - 1]["FDDate"]).ToString("dd/MM/yyyy");
                }
            }
        }

        private void txtsDate_TextChanged(object sender, EventArgs e)
        {
            FillGrid("TextChanged");
        }

        private void button1_Click(object sender, EventArgs e)
        {
            txtsDate.Clear();
            FillGrid("");
        }

        private void FlxSOTConfirmation_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlxSOTConfirmation.Row;
            int CurrentRow1 = FlxSOTConfirmation.MouseRow;
            if (CurrentRow >= 1 && CurrentRow1 > 0)
            {
                if (Convert.ToString(FlxSOTConfirmation[CurrentRow, 1]) != "")
                {
                    if (FlxSOTConfirmation.ColSel == 4)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SWFormButtonStatus(this, "Update");
                        //if (SW.ChkReverseData("This OT Confirmation", "OTCalculationHD", "OTDate", Convert.ToDateTime(FlxSOTConfirmation[CurrentRow, 3]).ToString("yyyy/MM/dd"), "", "", "OT Calculation") == false)
                        //{
                        //    BtnSubmit.Enabled = false;
                        //}
                        TblOT.SelectedTab = Add;
                        TxtLocationCode.Enabled = false;
                        dpkAttendanceDate.Enabled = false;
                        DataTable dt = new DataTable();
                        dt = BlayerObj.SelectFoodDeduction(Convert.ToString(FlxSOTConfirmation[CurrentRow, 1]), Convert.ToString(FlxSOTConfirmation[CurrentRow, 3]), MdlAuto.StrAccYear, "Select");
                        if (dt.Rows.Count > 0)
                        {
                            FlxGrdSalaryProcess.Rows.Count = 1;
                            TxtLocationCode.Text = Convert.ToString(FlxSOTConfirmation[CurrentRow, 1]);
                            TxtLocationName.Text = Convert.ToString(FlxSOTConfirmation[CurrentRow, 2]);
                            TxtDate.Text = Convert.ToString(FlxSOTConfirmation[CurrentRow, 3]);
                            for (int count = 1; count <= dt.Rows.Count; count++)
                            {
                                FlxGrdSalaryProcess.Rows.Add();
                                FlxGrdSalaryProcess[count, 1] = dt.Rows[count - 1]["EmployeeCode"].ToString();
                                FlxGrdSalaryProcess[count, 2] = dt.Rows[count - 1]["EmployeeName"].ToString();
                                FlxGrdSalaryProcess[count, 3] = dt.Rows[count - 1]["FoodDeduction"].ToString();


                                if (dt.Rows[count - 1]["FoodDeduction"].ToString() == "1")
                                {
                                    FlxGrdSalaryProcess.SetCellCheck(count, 3, CheckEnum.Checked);
                                }
                                else
                                {
                                    FlxGrdSalaryProcess.SetCellCheck(count, 3, CheckEnum.Unchecked);
                                }

                                //FlxGrdSalaryProcess[count, 4] = Convert.ToDateTime(dt.Rows[count - 1]["WorkedOTHours"]).ToLongTimeString();
                                //FlxGrdSalaryProcess[count, 5] = Convert.ToDateTime(dt.Rows[count - 1]["OTType"]).ToLongTimeString();
                                //FlxGrdSalaryProcess[count, 6] = Convert.ToDateTime(dt.Rows[count - 1]["TotalOTHours"]).ToLongTimeString();
                                //FlxGrdSalaryProcess[count, 7] = Convert.ToDateTime(dt.Rows[count - 1]["ApprovedOTHours"]).ToLongTimeString();
                                //FlxGrdSalaryProcess[count, 8] = dt.Rows[count - 1]["FoodAllowance"];
                                //FlxGrdSalaryProcess[count, 9] = dt.Rows[count - 1]["OTMin"];    
                            }
                            SW.SWRowHeaderNocomp(FlxGrdSalaryProcess);
                           // Total();
                           
                        }
                        FlxSOTConfirmation.Col = 1;

                    }
                    else if (FlxSOTConfirmation.ColSel == 5)
                    {
                        //if (SW.ChkReverseData("This OT Confirmation", "OTCalculationHD", "OTDate", Convert.ToDateTime(FlxSOTConfirmation[CurrentRow, 3]).ToString("yyyy/MM/dd"), "", "", "OT Calculation"))
                        //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BlayerObj.SelectFoodDeduction(Convert.ToString(FlxSOTConfirmation[CurrentRow, 1]), Convert.ToString(FlxSOTConfirmation[CurrentRow, 3]), MdlAuto.StrAccYear, "Delete");
                                StrDeleteErrorResult = BlayerObj.checkErrorinDatatableDelete(DeleteDtData);
                                FlxSOTConfirmation.Col = 1;
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                                FillGrid("");
                            }
                            FlxSOTConfirmation.Col = 1;
                       // }
                    }
                }
            }
        }

        private void TblOT_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TblOT.SelectedTab.Text == "Edit")
            {
                FillGrid("");
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                }
            }
           
        }

        private void dpkAttendanceDate_Validating(object sender, CancelEventArgs e)
        {
            if (TxtDate.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatDataTwo("Tbl_FoodDeduction", "FDDate", Convert.ToDateTime(TxtDate.Text).ToString("yyyy/MM/dd"), "LocationCode", TxtLocationCode.Text) == false)
                    {
                        MessageBox.Show("Date already exist");
                        TxtDate.Text = "";
                        TxtDate.Focus();
                    }
                }
            }
        }

        private void TxtDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtDate);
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
                BlayerObj.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
