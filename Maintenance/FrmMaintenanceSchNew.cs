using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmMaintenanceSchNew : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DataTable dt1 = new DataTable();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        public static string SelEntNo = "";
        String StrAction, ErrorResult;    
        private string MaintenCategory = "";
        int _intInc_No, _intInc_No1;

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
        public FrmMaintenanceSchNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "MainSchedule":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "MACMAINSCH", "MainSchedule", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Item":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "ITEMSELECT", "Item", MaintenCategory, "", TxtLocCode.Text, "", "", "", "", "", "");
                        break;
                    case "MaintenanceType":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "MainTypenew", "MaintenanceType", "", "", "", "", "", "", "", "", "");
                        break;
                    case "Location":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "BDMAINLOCATIONNew", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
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
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "MaintenanceType":
                        TxtMainCategory.Text = FrmViewNew.ListSubVar;
                        break;
                    case "MainSchedule":
                        TxtSEntry.Text=FrmViewNew.listvar;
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
        private void FillGrid(string Event)
        {

            SFlxGrdMainSch.Rows.Count = 1;
            DataTable dt = new DataTable();

            if (Event == "Show")
            {
                dt = BL.MachMainselect("Show1", "", "", "", "", "", "", "", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.MachMainselect("Fill1", "", "", "", "", "", "", "", "", "");
            }
            FillData(dt);
        }

        private void FillData(DataTable dt)
        {
            SFlxGrdMainSch.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    SFlxGrdMainSch.Rows.Add();
                    //SFlxGrdMainSch[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    //SFlxGrdMainSch[i + 1, 1] = dt.Rows[i]["MainCode"].ToString();
                    //SFlxGrdMainSch[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                    SFlxGrdMainSch[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                    SFlxGrdMainSch[i + 1, 3] = dt.Rows[i]["EntryNo"].ToString();
                    SFlxGrdMainSch[i + 1, 4] = dt.Rows[i]["MachineCode"].ToString();
                    SFlxGrdMainSch[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["MachineCode"].ToString());
                    //SFlxGrdMainSch[i + 1, 8] = dt.Rows[i]["MainCode"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(SFlxGrdMainSch);
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_MachMainScheduleHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                txtEntryNo.Text = "S" + Convert.ToString(String.Format("{0:D4}", _intInc_No));
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            }
        }

        private void FrmMaintenanceSch_Load(object sender, EventArgs e)
        {
            //FlxMainSchedule.Cols[4].Editor = this.DTPs;
            //FlxMainSchedule.Cols[5].Editor = this.DTPs;
            //FlxMainSchedule.Cols[6].Editor = this.DTPs;
            //FlxMainSchedule.Cols[7].Editor = this.DTPs;
            //FlxMainSchedule.Cols[8].Editor = this.DTPs;
            //FlxMainSchedule.Cols[9].Editor = this.DTPs;
            //FlxMainSchedule.Cols[10].Editor = this.DTPs;
            //FlxMainSchedule.Cols[11].Editor = this.DTPs;
            //FlxMainSchedule.Cols[12].Editor = this.DTPs;
            //FlxMainSchedule.Cols[13].Editor = this.DTPs;
            //FlxMainSchedule.Cols[14].Editor = this.DTPs;
            //FlxMainSchedule.Cols[15].Editor = this.DTPs;
            //Date();
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtMainCategory_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if ((TxtLocCode.Text != ""))
                {
                   
                    Callsearch("MaintenanceType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                    FrmV.ShowDialog(this);
                }

                else
                {
                    MessageBox.Show("Please Select The Location", SW.strCompanyName);
                }
            }
        }

        private void TxtMainCategory_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp1.Visible = true;
            }
        }

        private void TxtMainCategory_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp1.Visible = false;
            }
        }

        private void TxtMainCategory_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtLocCode.Text != "")
                    {
                       
                        Callsearch("MaintenanceType");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                        FrmV.ShowDialog(this);
                    }

                    else
                    {
                        MessageBox.Show("Please Select The Location", SW.strCompanyName);
                    }

                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtMainCategory_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if (TxtLocCode.Text != "")
                {
                   
                    {
                        Callsearch("MaintenanceType");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                        FrmV.ShowDialog(this);
                    }
                }

                else
                {
                    MessageBox.Show("Please Select The Location", SW.strCompanyName);
                }
            }
            e.Handled = true;
        }

        private void TxtMachiNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                        FrmV.ShowDialog(this);
                    }
               
            }   
        }

        private void TxtMachiNo_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
              
            }
        }

        private void TxtMachiNo_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
              
            }
        }

        private void TxtMachiNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                            FrmV.ShowDialog(this);
                        }
                }
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void TxtMachiNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                        FrmV.ShowDialog(this);
            }
        }

        private void TxtMainCategory_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FlxMainSchedule.Clear();
       
        }

        private void cbomonth_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void FlxMainSchedule_Validated(object sender, EventArgs e)
        {
             
        
        }
        private int GetWeekNumber(DateTime date)
        {
            DateTime beginningOfMonth = new DateTime(date.Year, date.Month, 1);

            while (date.Date.AddDays(1).DayOfWeek != CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek)
                date = date.AddDays(1);

            return (int)Math.Truncate((double)date.Subtract(beginningOfMonth).TotalDays / 7f) + 1;
        } 

        private void FlxMainSchedule_LeaveCell(object sender, EventArgs e)
        {
          
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    if (SW.ValidateForm(this))
                    {
                       
                          if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                StrAction = "Cancel";
                                SW.SWFormButtonStatus(this, StrAction);

                                SW.SWCntrlsClear(this);
                                //FillGrid("Show");
                                //FillGrid("Fill");
                                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            }
                     }

                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text != "&Submit")
                    {
                        //if (SW.ChkReverseData("This Maintenance ScheduleNo", "Tbl_MainScheduleConfHd", "SchEntryNo", TxtLocCode.Text + txtEntryNo.Text + "/" + txtAccYear.Text, "", "", "Maintenance Schedule Confirmation") == false)
                        //{
                        //    return;
                        //}
                        //else
                        //{
                        if (SW.ValidateForm(this))
                        {
                           // if (SW.SWFlxGridValidate(FlxMainSchedule))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, StrAction);
                                    SW.SWCntrlsClear(this);
                                   // FillGrid("Show");
                                    //FillGrid("Fill");
                                }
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

        private void InsertTable(String Type)
        {
           
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();

                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = "";
                DataRow DRow = null;
                DataRow DRow1 = null;
                if (StrAction == "Save")
                {
                    CodeGen();
                    if (SW.ChkRepeatData("Tbl_MachMainScheduleHd", "EntryNo", txtEntryNo.Text) == false)
                    {
                        return;
                    }
                }
                else if (StrAction == "Update")
                {
                    _intInc_No = Convert.ToInt32(txtEntryNo.Text.Substring(1, 4));
                }
                DtData1.Columns.Add(new DataColumn("MachineCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("MachineName", typeof(String)));
           
                DtData1.Columns.Add(new DataColumn("MaintainanceType", typeof(String)));
                DtData1.Columns.Add(new DataColumn("MaintainanceCat", typeof(String)));

               
                    if (FlxMainSchedule.Rows.Count > 0 && FlxMainSchedule.Cols.Count > 0)
                    {
                        for (int i = 1; i < FlxMainSchedule.Rows.Count; i++)
                        {
                            for (int j = 5; j < FlxMainSchedule.Cols.Count; j++)
                            {
                                if (Convert.ToString(FlxMainSchedule[i, j]) != "")
                                {
                                    DRow1 = DtData1.NewRow();
                                    DRow1["MachineCode"] = Convert.ToString(FlxMainSchedule[i, 1]);
                                    DRow1["MachineName"] = Convert.ToString(FlxMainSchedule[i, 2]);

                                    DRow1["MaintainanceType"] = Convert.ToString(FlxMainSchedule[i, 4]);
                                    DRow1["MaintainanceCat"] = SW.SWGet_NameThree("Maincode", "Tbl_MacChkHd", "ItemCode", Convert.ToString(FlxMainSchedule[i, 1]), "SchType", Convert.ToString(FlxMainSchedule[i, 4]), "MainType", CmbMainType.Text);
                                    DtData1.Rows.Add(DRow1);
                                }
                            }
                        }
                    }
                
                DtAllocate1 = DtData1;
                     
                    
                DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("CompanyReferenceNo", typeof(String)));
                DtData.Columns.Add(new DataColumn("Date", typeof(String)));
                DtData.Columns.Add(new DataColumn("SchFlag", typeof(String)));
                DtData.Columns.Add(new DataColumn("SchType", typeof(String)));
                DtData.Columns.Add(new DataColumn("MachineCode", typeof(String)));
               
                if (FlxMainSchedule.Rows.Count > 0 && FlxMainSchedule.Cols.Count > 0)
                {
                    for (int i = 1; i < FlxMainSchedule.Rows.Count; i++)
                    {
                        for (int j = 5; j < FlxMainSchedule.Cols.Count; j++)
                        {
                            if (Convert.ToString(FlxMainSchedule[i, j]) != "")
                            {
                                DRow = DtData.NewRow();
                                com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
                                DRow["EntryNo"] = com1.ToString();
                                if (Convert.ToBoolean(FlxMainSchedule[i, j]) == true)
                                {
                                    DRow["Date"] = 1;
                                }
                                else
                                {
                                    DRow["Date"] = 0;
                                }
                                DRow["CompanyReferenceNo"] = Convert.ToString(FlxMainSchedule[i, 3]);
                                DRow["SchFlag"] = Convert.ToString(FlxMainSchedule[0, j]);
                                DRow["SchType"] = Convert.ToString(FlxMainSchedule[i, 4]);
                                DRow["MachineCode"] = Convert.ToString(FlxMainSchedule[i, 1]);
                                DtData.Rows.Add(DRow);
                            }
                        }
                    }
                }
                DtAllocate = DtData;
               

                com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
               // DtInsert = BL.InsertMacMainSch(MaintenCategory,"", Type, "", "", "","", DtAllocate, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), com1.ToString(), txtenqdate.Text, Convert.ToString(_intInc_No), txtAccYear.Text, TxtLocCode.Text, TxtDummyNo.Text);
                DtInsert = BL.InsertMacMainSchNew(Type, com1.ToString(), MdlAuto.StrAccYear, Convert.ToString(_intInc_No), TxtLocCode.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), CmbMainType.Text, txtenqdate.Text, DtAllocate, DtAllocate1,txtyear.Text);
                ErrorResult = BL.checkErrorinDatatable(DtInsert);

                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + Convert.ToString(com1) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    int Rowcount = FlxMainSchedule.Rows.Count;
                    FlxMainSchedule.Rows.Count = Rowcount;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Maintenance", "Maintenance ScheduleNew");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CodeGen();
                    FlxMainSchedule.Rows.Count = 1;
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CmbMainType.SelectedIndex = 0;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntry.Clear();
                FillGrid("Show");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SFlxGrdMainSch_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMainSch.MouseRow > 0)
            {
                FlxMainSchedule.Select(-1, -1);
                int selectedRow = SFlxGrdMainSch.Row;

                if (SFlxGrdMainSch.ColSel == 6)
                {
                    SW.SetFunctionalrights("Maintenance", "Maintenance ScheduleNew");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        dateTimePicker1.Enabled = false;
                    }
                    else
                    {
                        dateTimePicker1.Enabled = true;
                    }
                    string sp = (Convert.ToString(SFlxGrdMainSch[selectedRow, 3]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    txtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
                    txtAccYear.Text = sps[1].ToString();
                    SelEntNo = Convert.ToString(SFlxGrdMainSch[selectedRow, 3]);
                    if (!SW.ChkReverseData("This Maintenance ScheduleNo", "Tbl_MainScheduleConfHd", "SchEntryNo", sp, "", "", "Maintenance Schedule Confirmation"))
                    {
                        BtnSubmit.Enabled = false;
                    }
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    DisplayMainSchHeaderTable();
                    BtnProcess.Enabled = false;
                    DisplayDtTable();
                    //DisplayDtTable("MainSchSelectDt", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), TxtMachiNo.Text, TxtSchedule.Text, txtyear.Text, MaintenCategory, TxtMainType.Text);
                    TbCtrlMainSch.SelectedTab = Add;
                    SFlxGrdMainSch.Col = 1;
                    //FlxGrdMacMainSch.Col = 1;
                    TxtLocCode.Focus();
                    //cbomonth.Visible = false;
                    //lblMonth.Visible = false;
                    //FlxGrdMacMainSch.Rows.Count = 1;
                    //FlxGrdMacMainSch.Rows.Count = 2;
                }

                else if (SFlxGrdMainSch.ColSel == 7)
                {
                    //if (MdlAuto.StrDelete == "0")
                    //{
                    //    MessageBox.Show("Delete not allowed", CompanyName);
                    //    return;
                    //}
                    SW.SetFunctionalrights("Maintenance", "Maintenance ScheduleNew");
                    SFlxGrdMainSch.Col = 1;
                    if (SW.ChkReverseData("This Schedule Entry No", "Tbl_MainScheduleConfHd", "SchEntryNo", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), "", "", "Maintenance Schedule Confirmation"))
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String DSchNo = Convert.ToString(SFlxGrdMainSch[selectedRow, 3]);
                            string TempSchNo = SW.SWGet_Name("EntryNo", "Tbl_MachMainScheduleHd", "EntryNo", DSchNo);
                            if (DSchNo == TempSchNo)
                            {
                                SW.SWCntrlsClear(this);
                                StrAction = "Delete";
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                String SchType = SW.SWGet_Name("SchType", "Tbl_MachMainScheduleHd", "EntryNo", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]));
                                DeleteDtData = BL.MachMainselect("Delete", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), Convert.ToString(SFlxGrdMainSch[selectedRow, 4]), SchType, "", "", MaintenCategory, Convert.ToString(SFlxGrdMainSch[selectedRow, 2]), "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    FlxMainSchedule.Rows.Count = 1;
                                    //FlxMainSchedule.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, "Cancel");
                               //     BtnProcess.Enabled = true;
                                    TxtLocCode.Focus();
                                 //   cbomonth.Visible = false;
                                 //   lblMonth.Visible = false;
                                    if (SFlxGrdMainSch.Rows.Count > 1)
                                    {
                                        FillGrid("Show");
                                       
                                        FillGrid("Fill");
                                       // FlxGrdMacMainSch.Col = 1;
                                        TxtLocCode.Focus();
                                   //     cbomonth.Visible = false;
                                      //  lblMonth.Visible = false;
                                    }
                                    else
                                    {
                                        FillGrid("Show");
                                       
                                        FillGrid("Fill");
                                       // FlxGrdMacMainSch.Col = 1;
                                   //     BtnProcess.Enabled = true;
                                        TxtLocCode.Focus();
                                      //  cbomonth.Visible = false;
                                       // lblMonth.Visible = false;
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
                                FillGrid("Show");
                              
                                FillGrid("Fill");
                                //FlxGrdMacMainSch.Col = 1;
                                TxtLocCode.Focus();
                           //     cbomonth.Visible = false;
                              //  lblMonth.Visible = false;
                            }
                        }
                    }
                }

            }
        }
        public void DisplayMainSchHeaderTable()
        {
            try
            {
                string com;
              //  com = TxtSchedule.Text;
                DataTable dt = new DataTable();
                int selectedRow = SFlxGrdMainSch.Row;
                dt = BL.MachMainselect("fillnew", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), "", "", "", "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    txtenqdate.Text = Convert.ToDateTime(dt.Rows[0]["Entry_Date"]).ToString("dd/MM/yyyy");
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                    CmbMainType.Text = dt.Rows[0]["MainType"].ToString();
                    txtyear.Text = dt.Rows[0]["MYear"].ToString();
                }

                
                int Rowcount = FlxMainSchedule.Rows.Count;
                FlxMainSchedule.Rows.Count = Rowcount;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable()
        {
            try
            {
                DataSet DS = new DataSet();
                int selectedRow = SFlxGrdMainSch.Row;
                DS = BL.MachMainselectNew("SelectDtnew", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), "", "", "", "", "",MdlAuto.StrAccYear, "", "");
                int selectedrow = FlxMainSchedule.RowSel;
                //String r;
                if (DS.Tables[0].Rows.Count > 0)
                {
                    head();
                    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
                    {
                        FlxMainSchedule.Rows.Add();
                        FlxMainSchedule[i + 1, 1] = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                        FlxMainSchedule[i + 1, 2] = DS.Tables[0].Rows[i]["MachineName"].ToString();
                        FlxMainSchedule[i + 1, 3] = DS.Tables[0].Rows[i]["CompanyReferenceNo"].ToString();
                        FlxMainSchedule[i + 1, 4] = DS.Tables[0].Rows[i]["SchType"].ToString();
                        if (DS.Tables[0].Rows[i][4].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 5] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 5] = false;
                        }
                        if (DS.Tables[0].Rows[i][5].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 6] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 6] = false;
                        }

                        if (DS.Tables[0].Rows[i][6].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 7] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 7] = false;
                        }
                        if (DS.Tables[0].Rows[i][7].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 8] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 8] = false;
                        }
                        if (DS.Tables[0].Rows[i][8].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 9] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 9] = false;
                        }
                        if (DS.Tables[0].Rows[i][9].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 10] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 10] = false;
                        }
                        if (DS.Tables[0].Rows[i][10].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 11] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 11] = false;
                        }
                        if (DS.Tables[0].Rows[i][11].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 12] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 12] = false;
                        }
                        if (DS.Tables[0].Rows[i][12].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 13] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 13] = false;
                        }
                        if (DS.Tables[0].Rows[i][13].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 14] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 14] = false;
                        }
                        if (DS.Tables[0].Rows[i][14].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 15] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 15] = false;
                        }
                        if (DS.Tables[0].Rows[i][15].ToString() == "1")
                        {
                            FlxMainSchedule[i + 1, 16] = true;
                        }
                        else
                        {
                            FlxMainSchedule[i + 1, 16] = false;
                        }










                        FlxMainSchedule[i + 1, 6] = DS.Tables[0].Rows[i][5].ToString();
                        FlxMainSchedule[i + 1, 7] = DS.Tables[0].Rows[i][6].ToString();
                        FlxMainSchedule[i + 1, 8] = DS.Tables[0].Rows[i][7].ToString();
                        FlxMainSchedule[i + 1, 9] = DS.Tables[0].Rows[i][8].ToString();
                        FlxMainSchedule[i + 1, 10] = DS.Tables[0].Rows[i][9].ToString();
                        FlxMainSchedule[i + 1, 11] = DS.Tables[0].Rows[i][10].ToString();
                        FlxMainSchedule[i + 1, 12] = DS.Tables[0].Rows[i][11].ToString();
                        FlxMainSchedule[i + 1, 13] = DS.Tables[0].Rows[i][12].ToString();
                        FlxMainSchedule[i + 1, 14] = DS.Tables[0].Rows[i][13].ToString();
                        FlxMainSchedule[i + 1, 15] = DS.Tables[0].Rows[i][14].ToString();
                        //for (int j = 4; j < FlxMainSchedule.Cols.Count; j++)
                        //{
                        //    FlxMainSchedule[i + 1, j] = Convert.ToDateTime(DS.Tables[1].Rows[j - 4]["Date"].ToString()).ToString("dd/MM/yyyy");
                        //}
                    }
                    SW.SWRowHeaderNoComp(FlxMainSchedule);
                }
                int Rowcount = FlxMainSchedule.Rows.Count;
                FlxMainSchedule.Rows.Count = Rowcount;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        //public void DisplayDtTable()
        //{
        //    try
        //    {
        //        DataSet DS = new DataSet();
        //        int selectedRow = SFlxGrdMainSch.Row;
        //        DS = BL.MachMainselectNew("SelectDtnew", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), "", "", "", "", "", "", "", "");
        //        int selectedrow = FlxMainSchedule.RowSel;
        //        //String r;
        //        if (DS.Tables[0].Rows.Count > 0)
        //        {
        //            head();
        //            for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
        //            {
        //                FlxMainSchedule.Rows.Add();
        //                FlxMainSchedule[i + 1, 1] = DS.Tables[0].Rows[i]["MachineCode"].ToString();
        //                FlxMainSchedule[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", DS.Tables[0].Rows[i]["MachineCode"].ToString());
        //                FlxMainSchedule[i + 1, 3] = DS.Tables[0].Rows[i]["SchType"].ToString();
        //                FlxMainSchedule[i + 1, i+4] = Convert.ToDateTime(DS.Tables[1].Rows[i]["Date"].ToString()).ToString("dd/MM/yyyy");
        //                SW.SWRowHeaderNoComp(FlxMainSchedule);

        //            }
        //        }
        //        int Rowcount = FlxMainSchedule.Rows.Count;
        //        FlxMainSchedule.Rows.Count = Rowcount;
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        //}


        private void TxtSEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainSchedule");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_Enter(object sender, EventArgs e)
        {
            LblSHelp2.Visible = true;
        }

        private void TxtSEntry_Leave(object sender, EventArgs e)
        {
            LblSHelp2.Visible = false;
        }

        private void TxtSEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainSchedule");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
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

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainSchedule");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MaintainSchNew");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (TxtSEntry.Text != "")
            {
                SFlxGrdMainSch.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.MachMainselect("MainSchSelectParticular", TxtSEntry.Text, "", "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        SFlxGrdMainSch.Rows.Add();
                        SFlxGrdMainSch[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                        SFlxGrdMainSch[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                        SFlxGrdMainSch[i + 1, 3] = dt.Rows[i]["EntryNo"].ToString();
                        SFlxGrdMainSch[i + 1, 4] = dt.Rows[i]["ItemCode"].ToString();
                        SFlxGrdMainSch[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        SFlxGrdMainSch[i + 1, 8] = dt.Rows[i]["MainCode"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(SFlxGrdMainSch);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Maintenance ScheduleNew");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);

                    FlxMainSchedule.Rows.Count = 1;
                    //CodeGen();
                    //FlxGrdMacMainSch.Rows.Count = 2;
                    StrAction = "Save";
                    if (StrAction == "Save")
                    {
                        dateTimePicker1.Enabled = true;
                    }
                    else
                    {
                        dateTimePicker1.Enabled = false;
                    }
                    FillGrid("Show");
                    TxtMainCategory.Focus();
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                    dt1.Rows.Clear();
                    BtnProcess.Enabled = true;
                    CmbMainType.SelectedIndex = 0;
                  
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlMainSch_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlMainSch.SelectedTab.Text == "Edit")
                {
                    TxtSEntry.Clear();
                    FillGrid("Fill");
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void lbls2_Click(object sender, EventArgs e)
        {

        }

        private void TxtSchedule_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtMachiNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblHelp4_Click(object sender, EventArgs e)
        {

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void lbls4_Click(object sender, EventArgs e)
        {

        }

        private void label12_Click(object sender, EventArgs e)
        {

        }

        private void lblhelp3_Click(object sender, EventArgs e)
        {

        }

        private void lbls3_Click(object sender, EventArgs e)
        {

        }

        private void lblMonth_Click(object sender, EventArgs e)
        {

        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void TxtMachiName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtMainType_TextChanged(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void lbls1_Click(object sender, EventArgs e)
        {

        }

        private void lblMachiname_Click(object sender, EventArgs e)
        {

        }

        private void lblMachiNo_Click(object sender, EventArgs e)
        {

        }
        public void head()
        {
            FlxMainSchedule.Rows.Count = 1;

            FlxMainSchedule[0, 1] = "Machine Code";
            FlxMainSchedule[0, 2] = "Machine Name";
            FlxMainSchedule[0, 3] = "CompanyReferenceNo";
            FlxMainSchedule[0, 4] = "Maintainance Type";
            FlxMainSchedule[0, 5] = "JAN - " + txtyear.Text;
            FlxMainSchedule[0, 6] = "FEB - " + txtyear.Text;
            FlxMainSchedule[0, 7] = "MAR - " + txtyear.Text;
            FlxMainSchedule[0, 8] = "APR - " + txtyear.Text;
            FlxMainSchedule[0, 9] = "MAY - " + txtyear.Text;
            FlxMainSchedule[0, 10] = "JUN - " + txtyear.Text;
            FlxMainSchedule[0, 11] = "JUL - " + txtyear.Text;
            FlxMainSchedule[0, 12] = "AUG - " + txtyear.Text;
            FlxMainSchedule[0, 13] = "SEP - " + txtyear.Text;
            FlxMainSchedule[0, 14] = "OCT - " + txtyear.Text;
            FlxMainSchedule[0, 15] = "NOV - " + txtyear.Text;
            FlxMainSchedule[0, 16] = "DEC - " + txtyear.Text;

        }


        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            if (txtyear.Text != "")
            {

                head();

                Process();
            }
            else
            {
                MessageBox.Show("Year Should not be empty", SW.strCompanyName);
                txtyear.Focus();
            }
           

            //DataTable dt = new DataTable();
           // dt = BL.MachMainselect("MainSchSelectParticular", TxtSEntry.Text, "", "", "", "", "", "", "", "");
            //if (dt.Rows.Count > 0)
            //{
            //    for (int i = 0; i < dt.Rows.Count; i++)
            //    {
            //        SFlxGrdMainSch.Rows.Add();
            //        SFlxGrdMainSch[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
            //        SFlxGrdMainSch[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
            //        SFlxGrdMainSch[i + 1, 3] = dt.Rows[i]["EntryNo"].ToString();
            //        SFlxGrdMainSch[i + 1, 4] = dt.Rows[i]["ItemCode"].ToString();
            //        SFlxGrdMainSch[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
            //        SFlxGrdMainSch[i + 1, 8] = dt.Rows[i]["MainCode"].ToString();
            //    }
            //}
            //SW.SWRowHeaderNocomp(SFlxGrdMainSch);
        }
        public void Process()
        {
            FlxMainSchedule.Cols[2].Width = 200;
            DataTable DT = new DataTable();
            DT = BL.MachMainselect("Process", "", "", "", "", "", "", CmbMainType.Text,"","");
            FlxMainSchedule.Rows.Count = 1;
            FlxMainSchedule.Cols.Fixed = 3;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxMainSchedule.Rows.Add();
                    FlxMainSchedule[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                    FlxMainSchedule[i + 1, 2] = DT.Rows[i]["ItemName"].ToString();
                    FlxMainSchedule[i + 1, 3] = DT.Rows[i]["CompanyReferenceNo"].ToString();
                    FlxMainSchedule[i + 1, 4] = DT.Rows[i]["SchType"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxMainSchedule);
            }
        
        }
        public void Date()
        {
           int row = FlxMainSchedule.Col;
           String strMonth=(Convert.ToString(FlxMainSchedule[0, row]).Substring(0,4));
           if (strMonth == "MAR ")
           {
               strMonth = "3";
           }
           String stryear = (Convert.ToString(FlxMainSchedule[0, row]).Substring(5, 5));
           int iMonthNo = Convert.ToDateTime("01-" + strMonth + "-2017").Month; 
           //int monthInDigit = DateTime.ParseExact(str, "MMM", CultureInfo.InvariantCulture).Month;    
           DTPs.MinDate = Convert.ToDateTime("01/01/"+ Convert.ToString(SW.STGenAccYear()).Substring(0,4));
           DTPs.MaxDate = Convert.ToDateTime("31/12/" + Convert.ToString(SW.STGenAccYear()).Substring(5, 4));
               //Convert.ToDateTime((DateTime.DaysInMonth(Convert.ToInt16(Convert.ToString(SW.STGenAccYear()).Substring(0, 4)), Convert.ToInt16(iMonthNo))) + '/' + "04" + '/' + Convert.ToString(SW.STGenAccYear()).Substring(5, 4));
           DateTime first_date = new DateTime(Convert.ToInt16(stryear), Convert.ToInt16(iMonthNo), 1);
           DTPs.MinDate = first_date;
           DateTime last_date = new DateTime(Convert.ToInt16(stryear), Convert.ToInt16(iMonthNo), DateTime.DaysInMonth(Convert.ToInt16(stryear), Convert.ToInt16(iMonthNo)));
           DTPs.MaxDate = last_date;
        }
        private void FlxMainSchedule_SetupEditor(object sender, RowColEventArgs e)
        {
           //FlxMainSchedule.Cols[4].Editor = this.DTPs;
           //FlxMainSchedule.Cols[5].Editor = this.DTPs;
           //FlxMainSchedule.Cols[6].Editor = this.DTPs;
           //FlxMainSchedule.Cols[7].Editor = this.DTPs;
           //FlxMainSchedule.Cols[8].Editor = this.DTPs;
           //FlxMainSchedule.Cols[9].Editor = this.DTPs;
           //FlxMainSchedule.Cols[10].Editor = this.DTPs;
           //FlxMainSchedule.Cols[11].Editor = this.DTPs;
           //FlxMainSchedule.Cols[12].Editor = this.DTPs;
           //FlxMainSchedule.Cols[13].Editor = this.DTPs;
           //FlxMainSchedule.Cols[14].Editor = this.DTPs;
           //FlxMainSchedule.Cols[15].Editor = this.DTPs;
           //Date();
        }
        public bool head1()
        {
            bool flag = true;
            string msg = "";
            int row = FlxMainSchedule.Row;
            int i = 0, k = 0, Count = 0;
            if (Convert.ToString(FlxMainSchedule[row, 4]) == "Halferly")
            {
                if (FlxMainSchedule.ColSel <= 10)
                {
                    i = 5;
                    k = 10;
                    msg = "First Halferly";
                }
                else if (FlxMainSchedule.ColSel <= 16)
                {
                    i = 11;
                    k = 16;
                    msg = "Second Halferly";
                }
            }
            else if (Convert.ToString(FlxMainSchedule[row, 4]) == "Quarterly")
            {
                if (FlxMainSchedule.ColSel <= 7)
                {
                    i = 5;
                    k = 7;
                    msg = "First Quarterly";
                }
                else if (FlxMainSchedule.ColSel <= 10)
                {
                    i = 8;
                    k = 10;
                    msg = "Second Quarterly";
                }
                else if (FlxMainSchedule.ColSel <= 13)
                {
                    i = 11;
                    k = 13;
                    msg = "Third Quarterly";
                }
                else if (FlxMainSchedule.ColSel <= 16)
                {
                    i = 14;
                    k = 16;
                    msg = "Fourth Quarterly";
                }

            }
            else if (Convert.ToString(FlxMainSchedule[row, 4]) == "Yearly")
            {
                i = 5;
                k = 16;
                msg = "Yearly";
            }
            for (int j = i; j <= k; j++)
            {
                if (Convert.ToString(FlxMainSchedule[row, j]) =="True")
                {
                    Count = Count + 1;
                    if (Count > 1)
                    {
                        flag = false;
                        for ( j = i; j <= k; j++)
                        {
                            FlxMainSchedule[row, j] = false;
                        }
                        MessageBox.Show("Please Select Any one  " + msg + "Month", SW.strCompanyName);
                    }
                }
            }

            return flag;

        }

        private void FlxMainSchedule_AfterEdit(object sender, RowColEventArgs e)
        {
        //    int selectedRow = FlxMainSchedule.Row;
        //    if (FlxMainSchedule[selectedRow, 3] == "Halferly")
        //    {
        //        //if(FlxMainSchedule
        //        //FlxMainSchedule.Cols[4].Editor.Enabled = false;
        //    }
        //    for (int i = 0; i < 3; i++)
        //    {
        //        for (int j = 0; j < 6; j++)
        //        {
        //            if (FlxMainSchedule[selectedRow, 3] == "Halferly")
        //            {
                       
        //            }
        //        }
        //    }
            if (head1() == false)
            {
                return;
            }

        }

        private void DTPs_ValueChanged(object sender, EventArgs e)
        {
            //int selectedRow = FlxMainSchedule.Row;
            //if (Convert.ToString(FlxMainSchedule[selectedRow, 3]) == "Halferly")
            //{
            //    if (FlxMainSchedule.ColSel == 5 || FlxMainSchedule.ColSel == 6 || FlxMainSchedule.ColSel == 7 || FlxMainSchedule.ColSel == 8 || FlxMainSchedule.ColSel == 9)
            //    {
            //        if (FlxMainSchedule[selectedRow, 4] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 4] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 4 || FlxMainSchedule.ColSel == 6 || FlxMainSchedule.ColSel == 7 || FlxMainSchedule.ColSel == 8 || FlxMainSchedule.ColSel == 9)
            //    {
            //        if (FlxMainSchedule[selectedRow, 5] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 5] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 5 || FlxMainSchedule.ColSel == 4 || FlxMainSchedule.ColSel == 7 || FlxMainSchedule.ColSel == 8 || FlxMainSchedule.ColSel == 9)
            //    {
            //        if (FlxMainSchedule[selectedRow, 6] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 6] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 5 || FlxMainSchedule.ColSel == 6 || FlxMainSchedule.ColSel == 4 || FlxMainSchedule.ColSel == 8 || FlxMainSchedule.ColSel == 9)
            //    {
            //        if (FlxMainSchedule[selectedRow, 7] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 7] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 5 || FlxMainSchedule.ColSel == 6 || FlxMainSchedule.ColSel == 7 || FlxMainSchedule.ColSel == 4 || FlxMainSchedule.ColSel == 9)
            //    {
            //        if (FlxMainSchedule[selectedRow, 8] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 8] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 5 || FlxMainSchedule.ColSel == 6 || FlxMainSchedule.ColSel == 7 || FlxMainSchedule.ColSel == 8 || FlxMainSchedule.ColSel == 4)
            //    {
            //        if (FlxMainSchedule[selectedRow, 9] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 9] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 11 || FlxMainSchedule.ColSel == 12 || FlxMainSchedule.ColSel == 13 || FlxMainSchedule.ColSel == 14 || FlxMainSchedule.ColSel == 15)
            //    {
            //        if (FlxMainSchedule[selectedRow, 10] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 10] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 10 || FlxMainSchedule.ColSel == 12 || FlxMainSchedule.ColSel == 13 || FlxMainSchedule.ColSel == 14 || FlxMainSchedule.ColSel == 15)
            //    {
            //        if (FlxMainSchedule[selectedRow, 11] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 11] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 11 || FlxMainSchedule.ColSel == 10 || FlxMainSchedule.ColSel == 13 || FlxMainSchedule.ColSel == 14 || FlxMainSchedule.ColSel == 15)
            //    {
            //        if (FlxMainSchedule[selectedRow, 12] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 12] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 11 || FlxMainSchedule.ColSel == 12 || FlxMainSchedule.ColSel == 10 || FlxMainSchedule.ColSel == 14 || FlxMainSchedule.ColSel == 15)
            //    {
            //        if (FlxMainSchedule[selectedRow, 13] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 13] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 11 || FlxMainSchedule.ColSel == 12 || FlxMainSchedule.ColSel == 13 || FlxMainSchedule.ColSel == 10 || FlxMainSchedule.ColSel == 15)
            //    {
            //        if (FlxMainSchedule[selectedRow, 14] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 14] = "";
            //        }
            //    }
            //    if (FlxMainSchedule.ColSel == 11 || FlxMainSchedule.ColSel == 12 || FlxMainSchedule.ColSel == 13 || FlxMainSchedule.ColSel == 14 || FlxMainSchedule.ColSel == 10)
            //    {
            //        if (FlxMainSchedule[selectedRow, 15] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 15] = "";
            //        }
            //    }
            //}
            //if (Convert.ToString(FlxMainSchedule[selectedRow, 3]) == "Yearly")
            //{
            //    if (FlxMainSchedule.ColSel == 4 || FlxMainSchedule.ColSel == 5 || FlxMainSchedule.ColSel == 6 || FlxMainSchedule.ColSel == 7 || FlxMainSchedule.ColSel == 8 || FlxMainSchedule.ColSel == 9 || FlxMainSchedule.ColSel == 10 || FlxMainSchedule.ColSel == 11 || FlxMainSchedule.ColSel == 12 || FlxMainSchedule.ColSel == 13 || FlxMainSchedule.ColSel == 14)
            //    {
            //        if (FlxMainSchedule[selectedRow, 15] != "")
            //        {
            //            FlxMainSchedule[selectedRow, 15] = "";
            //        }
            //    }
            //}
        } 

    }
}
