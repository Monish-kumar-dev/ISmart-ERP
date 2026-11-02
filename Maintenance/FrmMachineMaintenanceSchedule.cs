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
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmMachineMaintenanceSchedule : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        SqlConnection con;
        DataTable dst = new DataTable();
        String StrAction,ErrorResult;        
        private string MaintenCategory = "";
        private int CurrentPageIndex = 1;
        public static string SelEntNo="";
        private int TotalPage = 0;
        SqlCommand cmd;

        DataTable dt = new DataTable();

        int i;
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
        int _intInc_No, _intInc_No1;

       
        public FrmMachineMaintenanceSchedule()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtMainCategory.Focus();
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intInc_No = SW.SWGetMaxCode("Tbl_MachMainScheduleHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                txtEntryNo.Text = "S"+Convert.ToString(String.Format("{0:D4}", _intInc_No));
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear());
            }
        } 
      
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                if (TxtSchedule.Text == "Daily")
                {
                    InsertTable(StrFlagtype);
                }
                else
                {
                    InsertDate(StrFlagtype);
                }

            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                if (TxtSchedule.Text == "Daily")
                {
                    InsertTable(StrFlagtype);
                }
                else
                {
                    InsertDate(StrFlagtype);
                }

            }
        }
        private void InsertTable(String  Type)
        {
            int chk1 = 0;
            int chk2 = 0;
            int chk3 = 0;
            int chk4 = 0;
            int chk5 = 0;
            int chk6 = 0;
            int chk7 = 0;
            int chk8 = 0;
            int chk9 = 0;
            int chk10 = 0;
            int chk11 = 0;
            int chk12 = 0;
            int chk13 = 0;
            int chk14 = 0;
            int chk15 = 0;
            int chk16 = 0;
            int chk17 = 0; int chk18 = 0; int chk19 = 0; int chk20 = 0; int chk21 = 0;
            int chk22 = 0; int chk23 = 0; int chk24 = 0; int chk25 = 0; int chk26 = 0;
            int chk27 = 0; int chk28 = 0; int chk29 = 0; int chk30 = 0; int chk31 = 0;
            string com = TxtSchedule.Text;
            string month = "";
            if (TxtSchedule.Text == "Daily" || TxtSchedule.Text == "Weekly")
            {
                if (cbomonth.Text == "")
                {
                    MessageBox.Show("Month Should Not Be Empty", SW.strCompanyName);
                    cbomonth.Focus();
                }
                else
                {
                    month = cbomonth.SelectedItem.ToString();
                }
            }
            else
            {
                month = "0";
            }
                       
            
            if (TxtSchedule.Text == "Daily")
                {
                    DataTable DtInsert = new DataTable();
                    DataTable DtData = new DataTable();
                    DataTable DtAllocate = new DataTable();

                    DataRow DRow = null;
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
                    
                    DtData.Columns.Add(new DataColumn("CheckCode", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date1", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date2", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date3", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date4", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date5", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date6", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date7", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date8", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date9", typeof(int)));
                    DtData.Columns.Add(new DataColumn("Date10", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date11", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date12", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date13", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date14", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date15", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date16", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date17", typeof(int)));
                    DtData.Columns.Add(new DataColumn("Date18", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date19", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date20", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date21", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date22", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date23", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date24", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date25", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date26", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date27", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date28", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date29", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date30", typeof(String)));
                    DtData.Columns.Add(new DataColumn("Date31", typeof(String)));
                    DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

                    for (i = 1; i < FlxGrdMacMainSch.Rows.Count; i++)
                    {
                        DRow = DtData.NewRow();
                        String ch1 = Convert.ToString(FlxGrdMacMainSch[i, 5]);
                        String ch2 = Convert.ToString(FlxGrdMacMainSch[i, 6]);
                        String ch3 = Convert.ToString(FlxGrdMacMainSch[i, 7]);
                        String ch4 = Convert.ToString(FlxGrdMacMainSch[i, 8]);
                        String ch5 = Convert.ToString(FlxGrdMacMainSch[i, 9]);
                        String ch6 = Convert.ToString(FlxGrdMacMainSch[i, 10]);
                        String ch7 = Convert.ToString(FlxGrdMacMainSch[i, 11]);
                        String ch8 = Convert.ToString(FlxGrdMacMainSch[i, 12]);
                        String ch9 = Convert.ToString(FlxGrdMacMainSch[i, 13]);
                        String ch10 = Convert.ToString(FlxGrdMacMainSch[i, 14]);
                        String ch11 = Convert.ToString(FlxGrdMacMainSch[i, 15]);
                        String ch12 = Convert.ToString(FlxGrdMacMainSch[i, 16]);
                        String ch13 = Convert.ToString(FlxGrdMacMainSch[i, 17]);
                        String ch14 = Convert.ToString(FlxGrdMacMainSch[i, 18]);
                        String ch15 = Convert.ToString(FlxGrdMacMainSch[i, 19]);
                        String ch16 = Convert.ToString(FlxGrdMacMainSch[i, 20]);
                        String ch17 = Convert.ToString(FlxGrdMacMainSch[i, 21]);
                        String ch18 = Convert.ToString(FlxGrdMacMainSch[i, 22]);
                        String ch19 = Convert.ToString(FlxGrdMacMainSch[i, 23]);
                        String ch20 = Convert.ToString(FlxGrdMacMainSch[i, 24]);
                        String ch21 = Convert.ToString(FlxGrdMacMainSch[i, 25]);
                        String ch22 = Convert.ToString(FlxGrdMacMainSch[i, 26]);
                        String ch23 = Convert.ToString(FlxGrdMacMainSch[i, 27]);
                        String ch24 = Convert.ToString(FlxGrdMacMainSch[i, 28]);
                        String ch25 = Convert.ToString(FlxGrdMacMainSch[i, 29]);
                        String ch26 = Convert.ToString(FlxGrdMacMainSch[i, 30]);
                        String ch27 = Convert.ToString(FlxGrdMacMainSch[i, 31]);
                        String ch28 = Convert.ToString(FlxGrdMacMainSch[i, 32]);
                        String ch29 = Convert.ToString(FlxGrdMacMainSch[i, 33]);
                        String ch30 = Convert.ToString(FlxGrdMacMainSch[i, 34]);
                        String ch31 = Convert.ToString(FlxGrdMacMainSch[i, 35]);


                        if (ch1 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 5]) == false)
                        {
                            chk1 = 0;
                        }
                        else
                        {
                            chk1 = 1;
                        }
                        if (ch2 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 6]) == false)
                        {
                            chk2 = 0;
                        }
                        else
                        {
                            chk2 = 1;
                        }
                        if (ch3 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 7]) == false)
                        {
                            chk3 = 0;
                        }
                        else
                        {
                            chk3 = 1;
                        }
                        if (ch4 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 8]) == false)
                        {
                            chk4 = 0;
                        }
                        else
                        {
                            chk4 = 1;
                        }
                        if (ch5 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 9]) == false)
                        {
                            chk5 = 0;
                        }
                        else
                        {
                            chk5 = 1;
                        }
                        if (ch6 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 10]) == false)
                        {
                            chk6 = 0;
                        }
                        else
                        {
                            chk6 = 1;
                        }
                        if (ch7 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 11]) == false)
                        {
                            chk7 = 0;
                        }
                        else
                        {
                            chk7 = 1;
                        }
                        if (ch8 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 12]) == false)
                        {
                            chk8 = 0;
                        }
                        else
                        {
                            chk8 = 1;
                        }
                        if (ch9 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 13]) == false)
                        {
                            chk9 = 0;
                        }
                        else
                        {
                            chk9 = 1;
                        }
                        if (ch10 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 14]) == false)
                        {
                            chk10 = 0;
                        }
                        else
                        {
                            chk10 = 1;
                        }
                        if (ch11 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 15]) == false)
                        {
                            chk11 = 0;
                        }
                        else
                        {
                            chk11 = 1;
                        }
                        if (ch12 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 16]) == false)
                        {
                            chk12 = 0;
                        }
                        else
                        {
                            chk12 = 1;
                        }
                        if (ch13 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 17]) == false)
                        {
                            chk13 = 0;
                        }
                        else
                        {
                            chk13 = 1;
                        }
                        if (ch14 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 18]) == false)
                        {
                            chk14 = 0;
                        }
                        else
                        {
                            chk14 = 1;
                        }
                        if (ch15 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 19]) == false)
                        {
                            chk15 = 0;
                        }
                        else
                        {
                            chk15 = 1;
                        }
                        if (ch16 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 20]) == false)
                        {
                            chk16 = 0;
                        }
                        else
                        {
                            chk16 = 1;
                        }
                        if (ch17 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 21]) == false)
                        {
                            chk17 = 0;
                        }
                        else
                        {
                            chk17 = 1;
                        }
                        if (ch18 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 22]) == false)
                        {
                            chk18 = 0;
                        }
                        else
                        {
                            chk18 = 1;
                        }
                        if (ch19 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 23]) == false)
                        {
                            chk19 = 0;
                        }
                        else
                        {
                            chk19 = 1;
                        }
                        if (ch20 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 24]) == false)
                        {
                            chk20 = 0;
                        }
                        else
                        {
                            chk20 = 1;
                        }
                        if (ch21 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 25]) == false)
                        {
                            chk21 = 0;
                        }
                        else
                        {
                            chk21 = 1;
                        }
                        if (ch22 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 26]) == false)
                        {
                            chk22 = 0;
                        }
                        else
                        {
                            chk22 = 1;
                        }
                        if (ch23 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 27]) == false)
                        {
                            chk23 = 0;
                        }
                        else
                        {
                            chk23 = 1;
                        }
                        if (ch24 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 28]) == false)
                        {
                            chk24 = 0;
                        }
                        else
                        {
                            chk24 = 1;
                        }
                        if (ch25 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 29]) == false)
                        {
                            chk25 = 0;
                        }
                        else
                        {
                            chk25 = 1;
                        }
                        if (ch26 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 30]) == false)
                        {
                            chk26 = 0;
                        }
                        else
                        {
                            chk26 = 1;
                        }
                        if (ch27 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 31]) == false)
                        {
                            chk27 = 0;
                        }
                        else
                        {
                            chk27 = 1;
                        }
                        if (ch28 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 32]) == false)
                        {
                            chk28 = 0;
                        }
                        else
                        {
                            chk28 = 1;
                        }
                        if (ch29 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 33]) == false)
                        {
                            chk29 = 0;
                        }
                        else
                        {
                            chk29 = 1;
                        }
                        if (ch30 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 34]) == false)
                        {
                            chk30 = 0;
                        }
                        else
                        {
                            chk30 = 1;
                        }
                        if (ch31 == null || Convert.ToBoolean(FlxGrdMacMainSch[i, 35]) == false)
                        {
                            chk31 = 0;
                        }
                        else
                        {
                            chk31 = 1;
                        }
                        DRow["CheckCode"] = Convert.ToString(FlxGrdMacMainSch[i, 1]);
                        DRow["Date1"] = Convert.ToInt32(chk1);
                        DRow["Date2"] = Convert.ToInt32(chk2);
                        DRow["Date3"] = Convert.ToInt32(chk3);
                        DRow["Date4"] = Convert.ToInt32(chk4);
                        DRow["Date5"] = Convert.ToInt32(chk5);
                        DRow["Date6"] = Convert.ToInt32(chk6);
                        DRow["Date7"] = Convert.ToInt32(chk7);
                        DRow["Date8"] = Convert.ToInt32(chk8);
                        DRow["Date9"] = Convert.ToInt32(chk9);
                        DRow["Date10"] = Convert.ToInt32(chk10);
                        DRow["Date11"] = Convert.ToInt32(chk11);
                        DRow["Date12"] = Convert.ToInt32(chk12);
                        DRow["Date13"] = Convert.ToInt32(chk13);
                        DRow["Date14"] = Convert.ToInt32(chk14);
                        DRow["Date15"] = Convert.ToInt32(chk15);
                        DRow["Date16"] = Convert.ToInt32(chk16);
                        DRow["Date17"] = Convert.ToInt32(chk17);
                        DRow["Date18"] = Convert.ToInt32(chk18);
                        DRow["Date19"] = Convert.ToInt32(chk19);
                        DRow["Date20"] = Convert.ToInt32(chk20);
                        DRow["Date21"] = Convert.ToInt32(chk21);
                        DRow["Date22"] = Convert.ToInt32(chk22);
                        DRow["Date23"] = Convert.ToInt32 (chk23);
                        DRow["Date24"] = Convert.ToInt32(chk24);
                        DRow["Date25"] = Convert.ToInt32(chk25);
                        DRow["Date26"] = Convert.ToInt32(chk26);
                        DRow["Date27"] = Convert.ToInt32(chk27);
                        DRow["Date28"] = Convert.ToInt32(chk28);
                        DRow["Date29"] = Convert.ToInt32(chk29);
                        DRow["Date30"] = Convert.ToInt32(chk30);
                        DRow["Date31"] = Convert.ToInt32(chk31);
                        DRow["SINo"] = Convert.ToInt32(i);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                    string com1="";
                    
                    com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
                   
                    
                    DtInsert = BL.InsertMacMainSch(MaintenCategory, TxtMainType.Text, Type, TxtSchedule.Text, month,txtyear.Text, TxtMachiNo.Text, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), com1.ToString(), txtenqdate.Text, Convert.ToString(_intInc_No), txtAccYear.Text, TxtLocCode.Text,TxtDummyNo.Text,"");
                    ErrorResult = BL.checkErrorinDatatable(DtInsert);

                    if (ErrorResult == "No Error" || ErrorResult == "No Records")
                    {
                        MessageBox.Show("" + Convert.ToString(com1) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);                        
                        DtData.Rows.Clear();
                        int Rowcount = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = Rowcount;
                        SW.SWCntrlsClear(this);
                        SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        FillGrid("Show");
                        FillGrid("Fill");
                        txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        //CodeGen();
                        for (int i = 4; i <= 47; i++)
                        {
                        FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                        }
                        dst.Rows.Clear();
                        cbomonth.Enabled = true;
                        TxtSchedule.Enabled = true;
                        txtyear.ReadOnly = false;
                        BtnProcess.Enabled = true;
                        TxtLocCode.Focus();
                        cbomonth.Text = "";
                        cbomonth.Visible = false;
                        lblMonth.Visible = false;
                        txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        //FlxGrdMacMainSch.Rows.Count = 1;
                        //FlxGrdMacMainSch.Rows.Count = 2;
                        if (SFlxGrdMainSch.Rows.Count > 1)
                        {
                            int Rowcount1 = FlxGrdMacMainSch.Rows.Count;
                            FlxGrdMacMainSch.Rows.Count = Rowcount1;
                            FillGrid("Show");
                            CmbPageSize.SelectedIndex = 0;
                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                            TxtPageNo.Text = "1";
                            TxtPageNo.ReadOnly = false;
                            FillGrid("Fill");
                            //CodeGen();
                            for (int i = 4; i <= 47; i++)
                            {
                            FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                            }
                            dst.Rows.Clear();
                            cbomonth.Text = "";
                            cbomonth.Enabled = true;
                            TxtSchedule.Enabled = true;
                            txtyear.ReadOnly = false;
                            TxtLocCode.Focus();
                            cbomonth.Visible = false;
                            lblMonth.Visible = false;
                            txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            int Rowcount2 = FlxGrdMacMainSch.Rows.Count;
                            FlxGrdMacMainSch.Rows.Count = Rowcount2;
                            FillGrid("Show");
                            CmbPageSize.SelectedIndex = 0;
                            CmbPageSize.Text = "10";
                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                            TxtPageNo.Text = "1";
                            TxtPageNo.ReadOnly = true;
                            BtnFirst.Visible = false;
                            BtnLast.Visible = false;
                            BtnPrevious.Visible = false;
                            BtnNext.Visible = false;
                            TxtPageNo.Text = "1";
                            TxtPageNo.ReadOnly = true;
                            FillGrid("Fill");
                            //CodeGen();
                            for (int i = 4; i <= 47; i++)
                            {
                            FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                            }
                            dst.Rows.Clear();
                            cbomonth.Text = "";
                            cbomonth.Enabled = true;
                            TxtSchedule.Enabled = true;
                            txtyear.ReadOnly = false;
                            TxtLocCode.Focus();
                            cbomonth.Visible = false;
                            lblMonth.Visible = false;
                            txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }

                    }
                    else
                    {
                        MessageBox.Show("Error Result :" + ErrorResult.ToString());
                    }
                }
                            
        }
        private void InsertDate(String Type)
        {
            string com = TxtSchedule.Text;
            string month;
            if (cbomonth.Visible == true)
            {
                month = cbomonth.SelectedItem.ToString();
            }
            else
            {
                month = "0";
            }
            if (TxtSchedule.Text == "Daily" || TxtSchedule.Text == "Weekly")
            {
                if (cbomonth.Text == "")
                {
                    MessageBox.Show("Month Should Not Be Empty", SW.strCompanyName);
                    cbomonth.Focus();
                }               
            }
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
            DataTable DtInsertDate = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate1 = new DataTable();

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("CheckCode", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date1", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date2", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date3", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date4", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date5", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date6", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date7", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date8", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date9", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date10", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date11", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Date12", typeof(String)));
            DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 1; i < FlxGrdMacMainSch.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["CheckCode"] = Convert.ToString(FlxGrdMacMainSch[i, 1]);
                DRow1["Date1"] = Convert.ToString(FlxGrdMacMainSch[i, 36]);
                DRow1["Date2"] = Convert.ToString(FlxGrdMacMainSch[i, 37]);
                DRow1["Date3"] = Convert.ToString(FlxGrdMacMainSch[i, 38]);
                DRow1["Date4"] = Convert.ToString(FlxGrdMacMainSch[i, 39]);
                DRow1["Date5"] = Convert.ToString(FlxGrdMacMainSch[i, 40]);
                DRow1["Date6"] = Convert.ToString(FlxGrdMacMainSch[i, 41]);
                DRow1["Date7"] = Convert.ToString(FlxGrdMacMainSch[i, 42]);
                DRow1["Date8"] = Convert.ToString(FlxGrdMacMainSch[i, 43]);
                DRow1["Date9"] = Convert.ToString(FlxGrdMacMainSch[i, 44]);
                DRow1["Date10"] = Convert.ToString(FlxGrdMacMainSch[i, 45]);
                DRow1["Date11"] = Convert.ToString(FlxGrdMacMainSch[i, 46]);
                DRow1["Date12"] = Convert.ToString(FlxGrdMacMainSch[i, 47]);
                DRow1["SINo"] = Convert.ToInt32(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
            string com1 = "";
             com1 = TxtLocCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text;
            
            DtInsertDate = BL.InsertMacMainSch(MaintenCategory, TxtMainType.Text, Type, TxtSchedule.Text, month.ToString(), txtyear.Text, TxtMachiNo.Text, DtAllocate1, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),com1.ToString(), txtenqdate.Text,Convert.ToString(_intInc_No), txtAccYear.Text,TxtLocCode.Text,TxtDummyNo.Text,"");

                ErrorResult = BL.checkErrorinDatatable(DtInsertDate);

                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + Convert.ToString(com1) + " " + DtInsertDate.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);                                            
                    DtData1.Rows.Clear();
                    for (int j = 4; j <= 47; j++)
                    {
                        FlxGrdMacMainSch.Cols[j + 1].Visible = false;
                    }
                    int Rowcount = FlxGrdMacMainSch.Rows.Count;
                    FlxGrdMacMainSch.Rows.Count = Rowcount;
                    //FlxGrdMacMainSch.Rows.Count = 1;
                    //FlxGrdMacMainSch.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("Show");
                    FillGrid("Fill");
                    BtnProcess.Enabled = true;
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                   
                    dst.Rows.Clear();
                    TxtLocCode.Focus();
                    cbomonth.Text = "";
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
                    if (SFlxGrdMainSch.Rows.Count > 1)
                    {
                        int Rowcount1 = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = Rowcount1;
                        FillGrid("Show");
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = false;
                        FillGrid("Fill");
                        //CodeGen();
                        for (int j = 4; j <= 47; j++)
                        {
                            FlxGrdMacMainSch.Cols[j + 1].Visible = false;
                        }
                        dst.Rows.Clear();
                        TxtLocCode.Focus();
                        cbomonth.Text = "";
                        cbomonth.Visible = false;
                        lblMonth.Visible = false;
                        txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        int Rowcount2 = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = Rowcount2;
                        FillGrid("Show");
                        CmbPageSize.SelectedIndex = 0;
                        CmbPageSize.Text = "10";
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = true;
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = true;
                        FillGrid("Fill");
                        //CodeGen();
                        for (int j = 4; j <= 47; j++)
                        {
                            FlxGrdMacMainSch.Cols[j + 1].Visible = false;
                        }
                        dst.Rows.Clear();
                        TxtLocCode.Focus();
                        cbomonth.Text = "";
                        cbomonth.Visible = false;
                        lblMonth.Visible = false;
                        txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    }

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
  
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
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "ITEMSELECT", "Item", MaintenCategory,TxtMainType.Text,TxtLocCode.Text, "", "", "", "", "", "");
                        break;                                        
                    case "MaintenanceType":
                        SW.SWComSearch("MachineMaintenanceScheduleCallsearch", "MainType", "MaintenanceType", "", "", "", "", "", "", "", "", "");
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
                    case "MainSchedule":
                        TxtSEntry .Text = FrmViewNew.listvar;
                        break;
                    case "Item":
                        TxtMachiNo.Text = FrmViewNew.listvar;
                        TxtMachiName.Text = FrmViewNew.ListSubVar;
                        TxtSchedule.Text = FrmViewNew.ListSubVar1;
                        txtyear.Text = txtAccYear.Text;
                        TxtDummyNo.Text = FrmViewNew.ListSubVar2;
                        break;
                    case "MaintenanceType":
                        MaintenCategory = FrmViewNew.listvar;
                        TxtMainCategory.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);
                        TxtMainType.Text = FrmViewNew.ListSubVar1;
                        TxtMachiNo.Clear();
                        TxtMachiName.Clear();
                        TxtSchedule.Clear();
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

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.MachMainselect("Show", "", "", "", "","","", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
            else  if (rowCount % PageSize == 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }


        }

        private void FillGrid(string Event)
        {

            con = SW.SwotConnection();
            con.Open();
            SFlxGrdMainSch.Rows.Count = 1;
            DataTable dt = new DataTable();

            if (Event == "Show")
            {
                dt = BL.MachMainselect("Show", "", "", "", "", "", "", "","","");
            }
            else if (Event == "Fill")
            {
                dt = BL.MachMainselect("Fill", "", "", "", "", "","","", CurrentPageIndex.ToString(), CmbPageSize.Text);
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
                    SFlxGrdMainSch[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    //SFlxGrdMainSch[i + 1, 1] = dt.Rows[i]["MainCode"].ToString();
                    SFlxGrdMainSch[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                    SFlxGrdMainSch[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                    SFlxGrdMainSch[i + 1, 3] = dt.Rows[i]["EntryNo"].ToString();
                    SFlxGrdMainSch[i + 1, 4] = dt.Rows[i]["ItemCode"].ToString();
                    SFlxGrdMainSch[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    SFlxGrdMainSch[i + 1, 8] = dt.Rows[i]["MainCode"].ToString();
                }
            }
        }


        private void markcell(DataTable dst)
        {
            for (int i = 0; i < dst.Rows.Count; i++)
            {
                if (dst.Rows[i]["Date1"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i+1,5] = true;
                }
                if (dst.Rows[i]["Date2"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 6] = true;
                }
                if (dst.Rows[i]["Date3"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 7] = true;
                }
                if (dst.Rows[i]["Date4"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 8] = true;
                }
                if (dst.Rows[i]["Date5"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 9] = true;
                }
                if (dst.Rows[i]["Date6"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 10] = true;
                }
                if (dst.Rows[i]["Date7"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 11] = true;
                }
                if (dst.Rows[i]["Date8"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 12] = true;
                }
                if (dst.Rows[i]["Date9"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 13] = true;
                }
                if (dst.Rows[i]["Date10"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 14] = true;
                }
                if (dst.Rows[i]["Date11"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 15] = true;
                }
                if (dst.Rows[i]["Date12"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 16] = true;
                }
                if (dst.Rows[i]["Date13"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 17] = true;
                }
                if (dst.Rows[i]["Date14"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 18] = true;
                }
                if (dst.Rows[i]["Date15"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 19] = true;
                }
                if (dst.Rows[i]["Date16"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 20] = true;
                }
                if (dst.Rows[i]["Date17"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 21] = true;
                }
                if (dst.Rows[i]["Date18"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 22] = true;
                }
                if (dst.Rows[i]["Date19"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 23] = true;
                }
                if (dst.Rows[i]["Date20"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 24] = true;
                }
                if (dst.Rows[i]["Date21"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 25] = true;
                }
                if (dst.Rows[i]["Date22"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 26] = true;
                }
                if (dst.Rows[i]["Date23"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 27] = true;
                }
                if (dst.Rows[i]["Date24"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 28] = true;
                }
                if (dst.Rows[i]["Date25"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 29] = true;
                }
                if (dst.Rows[i]["Date26"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 30] = true;
                }
                if (dst.Rows[i]["Date27"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 31] = true;
                }
                if (dst.Rows[i]["Date28"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 32] = true;
                }
                if (dst.Rows[i]["Date29"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 33] = true;
                }
                if (dst.Rows[i]["Date30"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 34] = true;
                }
                if (dst.Rows[i]["Date31"].ToString() == "1")
                {
                    FlxGrdMacMainSch[i + 1, 35] = true;
                }
            }
        }
      
        private void markDate(DataTable dst)
        {
            for (int i = 0; i < dst.Rows.Count; i++)
            {
                if (dst.Rows[i]["Date1"].ToString() != "")
                {
                    FlxGrdMacMainSch[i+1,36] = Convert.ToDateTime(dst.Rows[i]["Date1"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date2"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 37] = Convert.ToDateTime(dst.Rows[i]["Date2"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date3"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 38] = Convert.ToDateTime(dst.Rows[i]["Date3"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date4"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 39] = Convert.ToDateTime(dst.Rows[i]["Date4"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date5"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 40] = Convert.ToDateTime(dst.Rows[i]["Date5"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date6"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 41] = Convert.ToDateTime(dst.Rows[i]["Date6"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date7"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 42] = Convert.ToDateTime(dst.Rows[i]["Date7"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date8"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 43] = Convert.ToDateTime(dst.Rows[i]["Date8"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date9"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 44] = Convert.ToDateTime(dst.Rows[i]["Date9"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date10"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 45] = Convert.ToDateTime(dst.Rows[i]["Date10"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date11"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 46] = Convert.ToDateTime(dst.Rows[i]["Date11"]).ToString("dd/MM/yyyy");
                }
                if (dst.Rows[i]["Date12"].ToString() != "")
                {
                    FlxGrdMacMainSch[i + 1, 47] = Convert.ToDateTime(dst.Rows[i]["Date12"]).ToString("dd/MM/yyyy");
                }
            }
        }
        public void DisplayHeaderTable()
        {
            try
            {
                string com;
                com = TxtSchedule.Text;
                DataSet ds = new DataSet();
                ds = BL.MachMainselectDs("MacChk", "", TxtMachiNo.Text, TxtSchedule.Text, "", "",MaintenCategory,TxtMainType.Text);
                int Rowcount = FlxGrdMacMainSch.Rows.Count;
                FlxGrdMacMainSch.Rows.Count = Rowcount;
                FlxGrdMacMainSch.Rows.Count = 1;
                //FlxGrdMacMainSch.Rows.Count = Rowcount;
                if (TxtSchedule.Text == "Daily")
                {
                    for (int i = 4; i <= 35; i++)
                    {
                        FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                    }
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        int j = 0;
                        while (j <= ds.Tables[0].Rows.Count - 1)
                        {
                            FlxGrdMacMainSch.Rows.Add();
                            FlxGrdMacMainSch[j + 1, 0] = ds.Tables[0].Rows[j]["RowNumber"].ToString();
                            FlxGrdMacMainSch[j + 1, 1] = ds.Tables[0].Rows[j]["CheckCode"].ToString();
                            FlxGrdMacMainSch[j + 1, 2] = ds.Tables[0].Rows[j]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[j + 1, 3] = ds.Tables[0].Rows[j]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[j + 1, 4] = ds.Tables[0].Rows[j]["Specification"].ToString();                            
                            j++;
                        }
                    }
                }
                else if (TxtSchedule.Text != "Daily")
                {
                    for (int i = 4; i <= 35; i++)
                    {
                        FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                    }
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        int j = 0;
                        while (j <= ds.Tables[0].Rows.Count - 1)
                        {                            
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[j + 1, 0] = ds.Tables[0].Rows[j]["RowNumber"].ToString();
                            FlxGrdMacMainSch[j + 1, 1] = ds.Tables[0].Rows[j]["CheckCode"].ToString();
                            FlxGrdMacMainSch[j + 1, 2] = ds.Tables[0].Rows[j]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[j + 1, 3] = ds.Tables[0].Rows[j]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[j + 1, 4] = ds.Tables[0].Rows[j]["Specification"].ToString();
                            j++;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayMainSchHeaderTable()
        {
            try
            {
                string com;
                com = TxtSchedule.Text;
                DataTable dt = new DataTable();
                dt = BL.MachMainselect("MainSchSelectParticular", SelEntNo, "", "", "", "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    txtenqdate.Text = Convert.ToDateTime(dt.Rows[0]["Entry_Date"]).ToString("dd/MM/yyyy");
                    MaintenCategory = dt.Rows[0]["MainCode"].ToString();
                    TxtMainCategory.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[0]["MainCode"].ToString());
                    TxtMainType.Text = dt.Rows[0]["MainType"].ToString();
                    TxtSchedule.Text = dt.Rows[0]["SchType"].ToString();
                    TxtSchedule.Enabled = false;
                    cbomonth.Enabled = false;
                    cbomonth.Text = dt.Rows[0]["SchMonth"].ToString();
                    txtyear.Text = dt.Rows[0]["SchYear"].ToString();
                    TxtMachiNo.Text = dt.Rows[0]["ItemCode"].ToString();
                    TxtMachiName.Text = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[0]["ItemCode"].ToString());
                    TxtLocCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                    TxtDummyNo.Text = dt.Rows[0]["DummyNo"].ToString();                       
                }

                int Rowcount = FlxGrdMacMainSch.Rows.Count;
                FlxGrdMacMainSch.Rows.Count = Rowcount;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Type, String EntryNo, String MachineCode, String ScheduleType, String Year,String MainCategory,String MainType)
        {
            try
            {
                string com;
                com = TxtSchedule.Text; ;
                for (int i = 4; i <= 47; i++)
                {
                    FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                }
                if (com == "Daily" || com != "Daily")
                {
                    dst = BL.MachMainselect(Type, EntryNo, MachineCode, ScheduleType,"", Year,MainCategory,MainType,"","");
                }
                //int Rowcount = FlxGrdMacMainSch.Rows.Count;
                //FlxGrdMacMainSch.Rows.Count = 1;
                //FlxGrdMacMainSch.Rows.Count = Rowcount;
               

                if (dst.Rows.Count > 0)
                {
                    if (TxtSchedule.Text == "Daily")
                    {
                        FlxGrdMacMainSch.Rows.Count = 1;
                        for (int i = 0; i < dst.Rows.Count; i++)
                        {                                                       
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[i+1,0] = dst.Rows[i]["SINo"].ToString();
                            FlxGrdMacMainSch[i+1,1] = dst.Rows[i]["CheckCode"].ToString();
                            FlxGrdMacMainSch[i+1,2] = dst.Rows[i]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[i+1,3] = dst.Rows[i]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[i+1,4] = dst.Rows[i]["Specification"].ToString();
                            string date = "01" + " " + cbomonth.Text + " " + txtyear.Text.Substring(0, 4);

                            DateTime dt = new DateTime();
                            dt = Convert.ToDateTime(date.ToString());
                            int month = dt.Month;
                            int day = dt.Day;
                            if (month == 1 || month == 3 || month == 5 || month == 7 || month == 8 || month == 10 || month == 12)
                            {
                                for (int j = day; j <= 31; j++)
                                {
                                    FlxGrdMacMainSch.Cols[j + 4].Visible = true;
                                    date = j + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                    FlxGrdMacMainSch.Cols[j + 4].Caption = date.ToString();
                                }
                            }
                            if (month == 2)
                            {

                                int r;
                                r = Convert.ToInt16(txtyear.Text.Substring(0, 4)) % 4;
                                if (r == 0)
                                {
                                    for (int j = day; j <= 29; j++)
                                    {
                                        FlxGrdMacMainSch.Cols[j + 5].Visible = true;
                                        date = j + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                        FlxGrdMacMainSch.Cols[j + 5].Caption = date.ToString();
                                        if (dst.Rows[i]["Date1"].ToString() == "1")
                                        {
                                            FlxGrdMacMainSch[i,5] = true;
                                        }
                                    }
                                }
                                else
                                {
                                    for (int j = day; j <= 28; j++)
                                    {
                                        FlxGrdMacMainSch.Cols[j + 4].Visible = true;
                                        date = j + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                        FlxGrdMacMainSch.Cols[j + 4].Caption = date.ToString();
                                        if (dst.Rows[i]["Date1"].ToString() == "1")
                                        {
                                            FlxGrdMacMainSch[i,4] = true;
                                        }
                                    }
                                }
                            }
                            if (month == 4 || month == 6 || month == 9 || month == 11)
                            {

                                for (int j = day; j <= 30; j++)
                                {
                                    FlxGrdMacMainSch.Cols[j + 5].Visible = true;
                                    date = j + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                    FlxGrdMacMainSch.Cols[j + 5].Caption = date.ToString();
                                }
                            }
                        }
                        markcell(dst); 
                    }
                    else if (TxtSchedule.Text == "Weekly")
                    {
                        int Rowcount = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = 1;
                      //  FlxGrdMacMainSch.Rows.Count = Rowcount;
               
                        for (int i = 0; i < dst.Rows.Count; i++)
                        {                                                       
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[i + 1, 0] = dst.Rows[i]["SINo"].ToString();
                            FlxGrdMacMainSch[i + 1, 1] = dst.Rows[i]["CheckCode"].ToString();
                            FlxGrdMacMainSch[i + 1, 2] = dst.Rows[i]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[i + 1, 3] = dst.Rows[i]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[i + 1, 4] = dst.Rows[i]["Specification"].ToString();
                            string date = "01" + " " + cbomonth.Text + " " + txtyear.Text.Substring(0, 4);

                            DateTime dt = new DateTime();
                            dt = Convert.ToDateTime(date.ToString());
                            int month = dt.Month;
                            int day = dt.Day;
                            string mth = "";
                            if (month == 1 || month == 3 || month == 5 || month == 7 || month == 8 || month == 10 || month == 12)
                            {
                                int j = 35;
                                //for (int k = day; k <= 31; k++)
                                //{
                                int k = day;
                                while (k <= 31)
                                {
                                    if (j >= 35)
                                    {
                                        FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                        date = 1 + "/" + k + "/" + txtyear.Text.Substring(0,4);
                                        switch (k)
                                        {
                                            case 1:
                                                mth = "1st Week";
                                                break;
                                            case 8:
                                                mth = "2nd Week";
                                                break;
                                            case 15:
                                                mth = "3rd Week";
                                                break;
                                            case 22:
                                                mth = "4th Week";
                                                break;
                                            case 29:
                                                mth = "5th Week";
                                                break;
                                            case 36:
                                                mth = "6th Week";
                                                break;
                                        }
                                        FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                    }
                                    k = k + 7;
                                    j++;
                                }

                            }
                            if (month == 2)
                            {
                                int r;
                                r = Convert.ToInt16(txtyear.Text.Substring(0, 4)) % 4;
                                if (r == 0)
                                {
                                    int j = 35;
                                    //for (int k = day; k <= 29; k++)
                                    //{
                                    int k = day;
                                    while (k <= 29)
                                    {
                                        if (j >= 35)
                                        {
                                            FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                            date = 1 + "/" + k + "/" + txtyear.Text.Substring(0, 4);
                                            switch (k)
                                            {
                                                case 1:
                                                    mth = "1st Week";
                                                    break;
                                                case 8:
                                                    mth = "2nd Week";
                                                    break;
                                                case 15:
                                                    mth = "3rd Week";
                                                    break;
                                                case 22:
                                                    mth = "4th Week";
                                                    break;
                                                case 29:
                                                    mth = "5th Week";
                                                    break;
                                            }
                                            FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                        }
                                        k = k + 7;
                                        j++;
                                    }
                                    //for (int i = day; i <= 29; i++)
                                    //{
                                    //    FlxGrdMacMainSch.Cols[i + 1].Visible = true;
                                    //    date = i + "/" + dt.Month + "/" + txtyear.Text;
                                    //    FlxGrdMacMainSch.Cols[i + 1].Caption = date.ToString();
                                    //    i = i + 6;
                                    //}
                                }
                                else
                                {
                                    int j = 35;
                                    //for (int k = day; k <= 28; k++)
                                    //{
                                    int k = day;
                                    while (k <= 28)
                                    {
                                        if (j >= 35)
                                        {
                                            FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                            date = 1 + "/" + k + "/" + txtyear.Text.Substring(0, 4);
                                            switch (k)
                                            {
                                                case 1:
                                                    mth = "1st Week";
                                                    break;
                                                case 8:
                                                    mth = "2nd Week";
                                                    break;
                                                case 15:
                                                    mth = "3rd Week";
                                                    break;
                                                case 22:
                                                    mth = "4th Week";
                                                    break;
                                                case 29:
                                                    mth = "5th Week";
                                                    break;
                                            }
                                            FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                        }
                                        k = k + 7;
                                        j++;
                                    }
                                    //for (int i = day; i <= 28; i++)
                                    //{
                                    //    FlxGrdMacMainSch.Cols[i + 1].Visible = true;
                                    //    date = i + "/" + dt.Month + "/" + txtyear.Text;
                                    //    FlxGrdMacMainSch.Cols[i + 1].Caption = date.ToString();
                                    //    i = i + 6;
                                    //}
                                }
                            }
                            if (month == 4 || month == 6 || month == 9 || month == 11)
                            {
                                int j = 35;
                                //for (int k = day; k <= 30; i++)
                                //{
                                int k = day;
                                while (k <= 30)
                                {
                                    if (j >= 35)
                                    {
                                        FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                        date = 1 + "/" + k + "/" + txtyear.Text.Substring(0, 4);
                                        switch (k)
                                        {
                                            case 1:
                                                mth = "1st Week";
                                                break;
                                            case 8:
                                                mth = "2nd Week";
                                                break;
                                            case 15:
                                                mth = "3rd Week";
                                                break;
                                            case 22:
                                                mth = "4th Week";
                                                break;
                                            case 29:
                                                mth = "5th Week";
                                                break;
                                        }
                                        FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                    }
                                    k = k + 7;
                                    j++;
                                }
                                //for (int i = day; i <= 30; i++)
                                //{
                                //    FlxGrdMacMainSch.Cols[i + 1].Visible = true;
                                //    date = i + "/" + dt.Month + "/" + txtyear.Text;
                                //    FlxGrdMacMainSch.Cols[i + 1].Caption = date.ToString();
                                //    i = i + 6;
                                //}
                            } 
                        }
                        markDate(dst);
                    }
                    if (TxtSchedule.Text == "Monthly")
                    {
                        int Rowcount = FlxGrdMacMainSch.Rows.Count;
                      //  FlxGrdMacMainSch.Rows.Count = 1;
                        FlxGrdMacMainSch.Rows.Count = Rowcount;
               
                        for (int i = 0; i < dst.Rows.Count; i++)
                        {
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[i + 1, 0] = dst.Rows[i]["SINo"].ToString();
                            FlxGrdMacMainSch[i + 1, 1] = dst.Rows[i]["CheckCode"].ToString();
                            FlxGrdMacMainSch[i + 1, 2] = dst.Rows[i]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[i + 1, 3] = dst.Rows[i]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[i + 1, 4] = dst.Rows[i]["Specification"].ToString();
                        }
                        string date = "";
                        string month = "";
                        int k = 35;
                        for (int j = 1; j <= 12; j++)
                        {
                            if (k >= 35)
                            {
                                FlxGrdMacMainSch.Cols[k + 1].Visible = true;
                                date = 1 + "/" + j + "/" + txtyear.Text.Substring(0, 4);
                                switch (j)
                                {
                                    case 1:
                                        month = "Jan";
                                        break;
                                    case 2:
                                        month = "Feb";
                                        break;
                                    case 3:
                                        month = "Mar";
                                        break;
                                    case 4:
                                        month = "Apr";
                                        break;
                                    case 5:
                                        month = "May";
                                        break;
                                    case 6:
                                        month = "Jun";
                                        break;
                                    case 7:
                                        month = "Jul";
                                        break;
                                    case 8:
                                        month = "Aug";
                                        break;
                                    case 9:
                                        month = "Sep";
                                        break;
                                    case 10:
                                        month = "Oct";
                                        break;
                                    case 11:
                                        month = "Nov";
                                        break;
                                    case 12:
                                        month = "Dec";
                                        break;
                                }
                                FlxGrdMacMainSch.Cols[k + 1].Caption = month.ToString();
                            }
                            k++;
                        }
                        FlxGrdMacMainSch.Rows.Count = FlxGrdMacMainSch.Rows.Count - 1;
                        markDate(dst);
                    }
                    if (TxtSchedule.Text == "Quarterly")
                    {
                        int Rowcount = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = 1;
                        //FlxGrdMacMainSch.Rows.Count = Rowcount;
               
                        for (int i = 0; i < dst.Rows.Count; i++)
                        {                            
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[i + 1, 0] = dst.Rows[i]["SINo"].ToString();
                            FlxGrdMacMainSch[i + 1, 1] = dst.Rows[i]["CheckCode"].ToString();
                            FlxGrdMacMainSch[i + 1, 2] = dst.Rows[i]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[i + 1, 3] = dst.Rows[i]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[i + 1, 4] = dst.Rows[i]["Specification"].ToString();
                        }
                        string date = "";
                        int k = 35;
                        int j = 1;
                        while (j <= 12)
                        {
                            if (k >= 35)
                            {
                                FlxGrdMacMainSch.Cols[k + 1].Visible = true;
                                date = 1 + "/" + j + "/" + txtyear.Text.Substring(0, 4);
                                string month = "";
                                switch (j)
                                {                                   
                                    case 1:
                                        month = "Jan-Mar";
                                        break;
                                    case 4:
                                        month = "Apr-Jun";
                                        break;
                                    case 7:
                                        month = "Jul-Sep";
                                        break;
                                    case 10:
                                        month = "Oct-Dec";
                                        break;                                    
                                }
                                FlxGrdMacMainSch.Cols[k + 1].Caption = month.ToString();
                            }
                            k++;
                            j = j + 3;
                        }

                        //for (int j = 1; j <= 12; j++)
                        //{
                        //    if (k >= 35)
                        //    {
                        //        FlxGrdMacMainSch.Cols[k + 1].Visible = true;
                        //        date = 1 + "/" + j + "/" + txtyear.Text;
                        //        string month = "";
                        //        switch (j)
                        //        {
                        //            case 1:
                        //                month = "Jan";
                        //                break;
                        //            case 2:
                        //                month = "Feb";
                        //                break;
                        //            case 3:
                        //                month = "Mar";
                        //                break;
                        //            case 4:
                        //                month = "Apr";
                        //                break;
                        //            case 5:
                        //                month = "May";
                        //                break;
                        //            case 6:
                        //                month = "Jun";
                        //                break;
                        //            case 7:
                        //                month = "Jul";
                        //                break;
                        //            case 8:
                        //                month = "Aug";
                        //                break;
                        //            case 9:
                        //                month = "Sep";
                        //                break;
                        //            case 10:
                        //                month = "Oct";
                        //                break;
                        //            case 11:
                        //                month = "Nov";
                        //                break;
                        //            case 12:
                        //                month = "Dec";
                        //                break;
                        //        }
                        //        FlxGrdMacMainSch.Cols[k + 1].Caption = month.ToString();
                        //    }
                        //    k++;
                        //    j = j + 2;
                        //}
                        markDate(dst);
                    }
                    if (TxtSchedule.Text == "Halferly")
                    {
                        int Rowcount = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = 1;
                     //   FlxGrdMacMainSch.Rows.Count = Rowcount;
               
                        for (int i = 0; i < dst.Rows.Count; i++)
                        {                           
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[i + 1, 0] = dst.Rows[i]["SINo"].ToString();
                            FlxGrdMacMainSch[i + 1, 1] = dst.Rows[i]["CheckCode"].ToString();
                            FlxGrdMacMainSch[i + 1, 2] = dst.Rows[i]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[i + 1, 3] = dst.Rows[i]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[i + 1, 4] = dst.Rows[i]["Specification"].ToString();
                        }
                        string date = "";
                        string month = "";
                        int k = 35;
                        int j = 1;
                        while (j <= 12)
                        {
                            if (k >= 35)
                            {
                                FlxGrdMacMainSch.Cols[k + 1].Visible = true;
                                date = 1 + "/" + j + "/" + txtyear.Text.Substring(0, 4);
                                switch (j)
                                {                                   
                                    case 1:
                                        month = "Apr-Sep";
                                        break;
                                    case 7:
                                        month = "Oct-Mar";
                                        break;                                    
                                }
                                FlxGrdMacMainSch.Cols[k + 1].Caption = month.ToString();
                            }
                            k++;
                            j = j + 6;
                        }
                        //for (int j = 1; j <= 12; j++)
                        //{
                        //    if (k >= 35)
                        //    {
                        //        FlxGrdMacMainSch.Cols[k + 1].Visible = true;
                        //        date = 1 + "/" + j + "/" + txtyear.Text;
                        //        switch (j)
                        //        {
                        //            case 1:
                        //                month = "Jan";
                        //                break;
                        //            case 2:
                        //                month = "Feb";
                        //                break;
                        //            case 3:
                        //                month = "Mar";
                        //                break;
                        //            case 4:
                        //                month = "Apr";
                        //                break;
                        //            case 5:
                        //                month = "May";
                        //                break;
                        //            case 6:
                        //                month = "Jun";
                        //                break;
                        //            case 7:
                        //                month = "Jul";
                        //                break;
                        //            case 8:
                        //                month = "Aug";
                        //                break;
                        //            case 9:
                        //                month = "Sep";
                        //                break;
                        //            case 10:
                        //                month = "Oct";
                        //                break;
                        //            case 11:
                        //                month = "Nov";
                        //                break;
                        //            case 12:
                        //                month = "Dec";
                        //                break;
                        //        }
                        //        FlxGrdMacMainSch.Cols[k + 1].Caption = month.ToString();
                        //    }
                        //    k++;
                        //    j = j + 5;
                        //}
                        markDate(dst);
                    }
                    if (TxtSchedule.Text == "Yearly")
                    {
                        int Rowcount = FlxGrdMacMainSch.Rows.Count;
                        FlxGrdMacMainSch.Rows.Count = 1;
                       // FlxGrdMacMainSch.Rows.Count = Rowcount;
               
                        for (int i = 0; i < dst.Rows.Count; i++)
                        {                            
                            FlxGrdMacMainSch.Rows.Add();                            
                            FlxGrdMacMainSch[i + 1, 0] = dst.Rows[i]["SINo"].ToString();
                            FlxGrdMacMainSch[i + 1, 1] = dst.Rows[i]["CheckCode"].ToString();
                            FlxGrdMacMainSch[i + 1, 2] = dst.Rows[i]["CheckPoints"].ToString();
                            FlxGrdMacMainSch[i + 1, 3] = dst.Rows[i]["ModeofCheck"].ToString();
                            FlxGrdMacMainSch[i + 1, 4] = dst.Rows[i]["Specification"].ToString();
                            FlxGrdMacMainSch.Cols[36].Visible = true;
                            FlxGrdMacMainSch.Cols[36].Caption = txtyear.Text.Substring(0, 4);
                        }
                        markDate(dst);
                    }

                }
               // FlxGrdMacMainSch.Rows.Count = FlxGrdMacMainSch.Rows.Count-1;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
              
        private void cboschdule_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }
        }
        private void cboschdule_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TxtSchedule.Text == "Monthly" || TxtSchedule.Text == "Quarterly" || TxtSchedule.Text == "Halferly" || TxtSchedule.Text == "Yearly")
            {
                lblMonth.Visible = false;
                cbomonth.Visible = false;
                lbls3.Visible = false;
                txtyear.Focus();
            }
            else
            {
                lblMonth.Visible = true;
                cbomonth.Visible = true;
                lbls3.Visible = true;
                cbomonth.Focus();
            }
        }
        private void FrmMachineMaintenanceSchedule_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWRowHeaderNocomp(FlxGrdMacMainSch);
                SW.SWRowHeaderNocomp(SFlxGrdMainSch);
                SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FlxGrdMacMainSch.Rows.Count = 1;                
                FlxGrdMacMainSch.Rows.Count = 2;
                SW.SWFormColor(this);
                FillGrid("Show");
                FillGrid("Fill");
                CmbPageSize.SelectedIndex = 0;
                txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtLocCode.Focus();
                cbomonth.Visible = false;
                lblMonth.Visible = false;
               // CodeGen();
                if (SFlxGrdMainSch.Rows.Count > 1)
                {
                    FillGrid("Show");
                    CmbPageSize.SelectedIndex = 1;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    FillGrid("Fill");
                    TxtLocCode.Focus();
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
                }
                else
                {
                    FillGrid("Show");
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = true;
                    FillGrid("Fill");
                    TxtLocCode.Focus();
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
                    FlxGrdMacMainSch.Rows.Count = 2;
                }
                new FormBorderizer(this.Controls);
                TxtLocCode.Focus();
                cbomonth.Visible = false;
                lblMonth.Visible = false;
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void cbomonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        private void cbomonth_KeyDown(object sender, KeyEventArgs e)
        {
            int ascii = Convert.ToInt16(e.KeyCode);
            if (ascii != 38 && ascii != 40)
            {
                e.Handled = true;
            }
        }
        private void txtyear_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                SW.SWNumeric(txtyear.Text, e);
            }
            else
            {
                txtyear.ReadOnly = true;
            }
        }
       
        private void TxtMachiNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if ((TxtMainType.Text != "") && (TxtMainCategory.Text != ""))
                {
                    //if (StrAction == "Save")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (TxtMainCategory.Text == "")
                {
                    MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
                    TxtMainCategory.Focus();
                }
                                           
            }            
        }
        private void TxtMachiNo_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp3.Visible = true;
            }
        }
        private void TxtMachiNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if ((TxtMainType.Text != "") && (TxtMainCategory.Text != ""))
                    {
                        //if (StrAction == "Save")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else if (TxtMainCategory.Text == "")
                    {
                        MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
                        TxtMainCategory.Focus();
                    }
                    //else if ((TxtMainType.Text == "") && (TxtMainCategory.Text != ""))
                    //{
                    //    MessageBox.Show("Please Select Maintenance Type", SW.strCompanyName);
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please Select  Maintenance Category and Maintenance Type", SW.strCompanyName);
                    //} 
                                        
                }
                 e.SuppressKeyPress = false;
                 e.Handled = true;
            }
        }
        private void TxtMachiNo_Leave(object sender, EventArgs e)
        {
            lblhelp3.Visible = false;
        }
        private void TxtMachiName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
        private void TxtMachiName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }
        private void TxtMachiNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                if ((TxtMainType.Text != "") && (TxtMainCategory.Text != ""))
                {
                    //if (StrAction == "Save")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                        FrmV.ShowDialog(this); 
                    }
                }
                else if (TxtMainCategory.Text == "")
                {
                    MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
                    TxtMainCategory.Focus();
                }
                //else if ((TxtMainType.Text == "") && (TxtMainCategory.Text != ""))
                //{
                //    MessageBox.Show("Please Select Maintenance Type", SW.strCompanyName);
                //}
                //else
                //{
                //    MessageBox.Show("Please Select  Maintenance Category and Maintenance Type", SW.strCompanyName);
                //}                 
            }
        }

        private void cboschdule_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
       
      
        private void txtEntryNo_Leave(object sender, EventArgs e)
        {
            lblhelp3.Visible = false;
        }

        private void txtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmMachineMaintenanceSchedule_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FrmMachineMaintenanceSchedule_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Machine Maintenance Schedule", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Machine Maintenance Schedule", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

                MessageBox.Show(ex.Message.ToString());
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

        private void TxtSEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainSchedule");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainSchedule");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    if ((TxtSchedule.Text == "Daily") || (TxtSchedule.Text == "Weekly"))
                    {
                        cbomonth.Tag = "S Month";
                    }
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWFlxGridValidate(FlxGrdMacMainSch))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, StrAction);
                                    FlxGrdMacMainSch.Rows.Count = 1;
                                    FlxGrdMacMainSch.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    FillGrid("Show");
                                    FillGrid("Fill");
                                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                }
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
                                if (SW.SWFlxGridValidate(FlxGrdMacMainSch))
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                        StrAction = "Cancel";
                                        SW.SWFormButtonStatus(this, StrAction);
                                        FlxGrdMacMainSch.Rows.Count = 1;
                                        FlxGrdMacMainSch.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        FillGrid("Show");
                                        FillGrid("Fill");                                                                      
                                    }
                                }
                            }
                        //}
                    }
                }
                //if (txtEntryNo.Text == "")
                //{
                //    MessageBox.Show("Entry No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    txtEntryNo.Focus();
                //}
                //if (BtnSubmit.Text != "&Submit")
                //{
                //    if (SW.ChkReverseData("This Maintenance ScheduleNo", "Tbl_MainScheduleConfHd", "SchEntryNo", TxtLocCode.Text + txtEntryNo.Text + "/" + txtAccYear, "", "", "Maintenance Schedule Confirmation") == false)
                //    {
                //        return;
                //    }
                //    else
                //    {
                //        if (SW.SWFlxGridValidate(FlxGrdMacMainSch))
                //        {
                //            if (SW.ValidateForm(this))
                //            {
                //                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //                {
                //                    ChangeRecord(StrAction);
                //                    FlxGrdMacMainSch.Rows.Count = 1;
                //                    SW.SWCntrlsClear(this);
                //                    FillGrid("Show");
                //                    FillGrid("Fill");
                //                    //CodeGen();                                   
                //                }
                //            }
                //        }
                //    }
                //}
                //else
                //{
                //    if (SW.SWFlxGridValidate(FlxGrdMacMainSch))
                //    {
                //        if (SW.ValidateForm(this))
                //        {
                //            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //            {
                //                ChangeRecord(StrAction);
                //                FlxGrdMacMainSch.Rows.Count = 1;
                //                SW.SWCntrlsClear(this);
                //                FillGrid("Show");
                //                FillGrid("Fill");
                //                //CodeGen();                                
                //            }
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMainCategory_DoubleClick(object sender, EventArgs e)
        {      
            if (BtnSubmit.Text == "&Submit")
            {
                if ((TxtLocCode.Text != ""))
                {
                    //if (StrAction == "Save")
                    //{
                        Callsearch("MaintenanceType");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                        FrmV.ShowDialog(this);
                    //}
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
                        //if (StrAction == "Save")
                        //{
                            Callsearch("MaintenanceType");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                            FrmV.ShowDialog(this);
                        //}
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
                if (TxtLocCode.Text!="")
                {
                    //if (StrAction == "Save")
                    {
                        Callsearch("MaintenanceType");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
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

        private void TxtMainType_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("MAINTTYPE");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtMainType_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                LblHelp4.Visible = true;
            }
        }

        private void TxtMainType_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                LblHelp4.Visible = false;
            }
        }

        private void TxtMainType_KeyDown(object sender, KeyEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MAINTTYPE");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtMainType_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MAINTTYPE");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TbCtrlMainSch_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (FlxGrdMacMainSch.Rows.Count < 1)
                {
                    FlxGrdMacMainSch.Rows.Count = 1;                    
                    FlxGrdMacMainSch.Rows.Count = 2;
                }
                if (TbCtrlMainSch.SelectedTab.Text == "Edit")
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid("Fill");
                    FlxGrdMacMainSch.Rows.Count = 1;
                    FlxGrdMacMainSch.Rows.Count = 2;
                    //SW.SWCntrlsClear(this);
                    TxtPageNo.ReadOnly = false;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    FillGrid("Fill");
                    //CodeGen();
                    for (int j = 4; j <= 47; j++)
                    {
                        FlxGrdMacMainSch.Cols[j + 1].Visible = false;
                    }
                    dst.Rows.Clear();
                    cbomonth.Enabled = true;
                    TxtSchedule.Enabled = true;
                    txtyear.ReadOnly = false;
                    if (SFlxGrdMainSch.Rows.Count > 1)
                    {
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = false;
                    }
                    else
                    {
                        TxtPageNo.Text = "1";
                        TxtPageNo.ReadOnly = true;
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                        FlxGrdMacMainSch.Rows.Count = 1;
                        FlxGrdMacMainSch.Rows.Count = 2;
                    }

                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid("Fill");
                    txtenqdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        if (FlxGrdMacMainSch.Rows.Count < 1)
                        {
                            FlxGrdMacMainSch.Rows.Count = 1;                            
                            FlxGrdMacMainSch.Rows.Count = 2;
                        }
                        SW.SWCntrlsClear(this);
                        //CodeGen();
                        for (int j = 4; j <= 47; j++)
                        {
                            FlxGrdMacMainSch.Cols[j + 1].Visible = false;
                        }
                        dst.Rows.Clear();
                        cbomonth.Enabled = true;
                        TxtSchedule.Enabled = true;
                        txtyear.ReadOnly = false;
                        BtnProcess.Enabled = true;
                        txtenqdate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtLocCode.Focus();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    FlxGrdMacMainSch.Rows.Count = 1;
                    //CodeGen();
                    //FlxGrdMacMainSch.Rows.Count = 2;
                    StrAction = "Save";
                    FillGrid("Show");
                    FlxGrdMacMainSch.Rows.Count = 2;
                    TxtMainCategory.Focus();
                    txtenqdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //CodeGen();
                    for (int i = 4; i <= 47; i++)
                    {
                        FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                    }
                    dst.Rows.Clear();
                    cbomonth.Enabled = true;
                    TxtSchedule.Enabled = true;
                    txtyear.ReadOnly = false;                    
                    BtnProcess.Enabled = true;
                    TxtLocCode.Focus();
                    cbomonth.Text = "";
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
                }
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

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (SFlxGrdMainSch.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");
                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }

                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (SFlxGrdMainSch.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid("Show");
            FillGrid("Fill");
            TxtPageNo_Validated("", e);
        }

        private void SFlxGrdMainSch_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMainSch.MouseRow > 0)
            {
                int selectedRow = SFlxGrdMainSch.Row;

                if (SFlxGrdMainSch.ColSel == 6)
                {
                    SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";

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
                    if (TxtSchedule.Text == "Daily")
                    {
                        DisplayDtTable("MainSchSelectDt", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), TxtMachiNo.Text, TxtSchedule.Text, txtyear.Text, MaintenCategory, TxtMainType.Text);
                    }
                    if (TxtSchedule.Text != "Daily")
                    {
                        DisplayDtTable("MainSchDateSelect", Convert.ToString(SFlxGrdMainSch[selectedRow, 3]), TxtMachiNo.Text, TxtSchedule.Text, txtyear.Text, MaintenCategory, TxtMainType.Text);
                    }
                    TbCtrlMainSch.SelectedTab= Add;
                    SFlxGrdMainSch.Col = 1;
                    FlxGrdMacMainSch.Col = 1;
                    TxtLocCode.Focus();
                    cbomonth.Visible = false;
                    lblMonth.Visible = false;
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
                    SW.SetFunctionalrights("Maintenance", "Maintenance Schedule");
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
                                    FlxGrdMacMainSch.Rows.Count = 1;
                                    FlxGrdMacMainSch.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Cancel";
                                    SW.SWFormButtonStatus(this, "Cancel");
                                    BtnProcess.Enabled = true;
                                    TxtLocCode.Focus();
                                    cbomonth.Visible = false;
                                    lblMonth.Visible = false;
                                    if (SFlxGrdMainSch.Rows.Count > 1)
                                    {
                                        FillGrid("Show");
                                        CmbPageSize.SelectedIndex = 1;
                                        CmbPageSize.SelectedIndex = 0;
                                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                        FillGrid("Fill");
                                        FlxGrdMacMainSch.Col = 1;
                                        TxtLocCode.Focus();
                                        cbomonth.Visible = false;
                                        lblMonth.Visible = false;
                                    }
                                    else
                                    {
                                        FillGrid("Show");
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        BtnFirst.Visible = false;
                                        BtnLast.Visible = false;
                                        BtnPrevious.Visible = false;
                                        BtnNext.Visible = false;
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                        FillGrid("Fill");
                                        FlxGrdMacMainSch.Col = 1;
                                        BtnProcess.Enabled = true;
                                        TxtLocCode.Focus();
                                        cbomonth.Visible = false;
                                        lblMonth.Visible = false;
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
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                TxtPageNo.Text = "1";
                                TxtPageNo.ReadOnly = false;
                                FillGrid("Fill");
                                FlxGrdMacMainSch.Col = 1;
                                TxtLocCode.Focus();
                                cbomonth.Visible = false;
                                lblMonth.Visible = false; 
                            }
                        }
                    }
                }

            }
        }

        private void FrmMachineMaintenanceSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            if (SFlxGrdMainSch.Rows.Count > 1)
            {
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = false;
            }
            else
            {
                TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;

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

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MainSchedule");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtSchedule_TextChanged(object sender, EventArgs e)
        {
            if (TxtSchedule.Text == "Monthly" || TxtSchedule.Text == "Quarterly" || TxtSchedule.Text == "Halferly" || TxtSchedule.Text == "Yearly")
            {
                lblMonth.Visible = false;
                cbomonth.Visible = false;
                lbls3.Visible = false;
                txtyear.Focus();
            }
            else
            {
                lblMonth.Visible = true;
                cbomonth.Visible = true;
                lbls3.Visible = true;
                cbomonth.Focus();
            }
        }
        //public static IChromosome To<T>(this DateTime date)
        private int GetWeekNumber(DateTime date)
        {
            DateTime beginningOfMonth = new DateTime(date.Year, date.Month, 1);

            while (date.Date.AddDays(1).DayOfWeek != CultureInfo.CurrentCulture.DateTimeFormat.FirstDayOfWeek)
                date = date.AddDays(1);

            return (int)Math.Truncate((double)date.Subtract(beginningOfMonth).TotalDays / 7f) + 1;
        } 

        private void FlxGrdMacMainSch_LeaveCell(object sender, EventArgs e)
        {            
            int SelectRow = FlxGrdMacMainSch.Row;
            //
            if (FlxGrdMacMainSch.ColSel > 4)
            {
                if (TxtSchedule.Text != "Daily")
                {
                    if (TxtSchedule.Text == "Weekly")
                    {
                        Calendar calendar = CultureInfo.CurrentCulture.Calendar;
                        int Month = cbomonth.SelectedIndex + 1;
                        int SlectCol = FlxGrdMacMainSch.ColSel;
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, SlectCol])))
                        {
                            if ((string)FlxGrdMacMainSch[0, SlectCol] == "1st Week")
                            {
                                String SelectDate;
                                int SelectMonth;
                                String Year = "";
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                                DateTime First = new DateTime();
                                First = Convert.ToDateTime(SelectDate);
                                Year = First.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 1;
                                                if (SelectValue == GetWeekNumber(First))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select First Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 1;
                                                if (SelectValue == GetWeekNumber(First))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select First Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }

                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "2nd Week")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                DateTime Second = new DateTime();
                                Second = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 37]);
                                Year = Second.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 2;
                                                if (SelectValue == GetWeekNumber(Second))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Second Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 2;
                                                if (SelectValue == GetWeekNumber(Second))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Second Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }

                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "3rd Week")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 38]);
                                DateTime Third = new DateTime();
                                Third = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 38]);
                                Year = Third.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 3;
                                                if (SelectValue == GetWeekNumber(Third))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Third Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 3;
                                                if (SelectValue == GetWeekNumber(Third))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Third Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }

                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "4th Week")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 39]);
                                DateTime Fourth = new DateTime();
                                Fourth = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 39]);
                                Year = Fourth.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {

                                                int SelectValue = 4;
                                                if (SelectValue == GetWeekNumber(Fourth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fourth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }

                                }

                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {

                                                int SelectValue = 4;
                                                if (SelectValue == GetWeekNumber(Fourth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fourth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        } 
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "5th Week")
                            {
                                String SelectDate, Year;
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 40]);
                                DateTime Fifth = new DateTime();
                                Fifth = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 40]);
                                Year = Fifth.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 5;
                                                int b = GetWeekNumber(Fifth);
                                                if (SelectValue == GetWeekNumber(Fifth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fifth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 5;
                                                int b = GetWeekNumber(Fifth);
                                                if (SelectValue == GetWeekNumber(Fifth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fifth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }

                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "6th Week")
                            {
                                String SelectDate, Year;
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 41]);
                                DateTime Sixth = new DateTime();
                                Sixth = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 41]);
                                Year = Sixth.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 6;
                                                int b = GetWeekNumber(Sixth);
                                                if (SelectValue == GetWeekNumber(Sixth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Sixth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 6;
                                                int b = GetWeekNumber(Sixth);
                                                if (SelectValue == GetWeekNumber(Sixth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Sixth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }

                        }

                    }

                    else if (TxtSchedule.Text == "Monthly")
                    {
                        Calendar calendar = CultureInfo.CurrentCulture.Calendar;
                        int SlectCol = FlxGrdMacMainSch.ColSel;
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, SlectCol])))
                        {
                            if (((string)FlxGrdMacMainSch[0, SlectCol] == "Jan"))
                            {
                                String SelectDate,Year="";
                                int Month = 1;
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {
                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select January Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Feb")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                int Month = 2;
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select February Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Mar")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 38]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                int Month = 3;
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select March Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Apr")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 39]);
                                Year=Convert.ToDateTime(SelectDate).Year.ToString();
                                int Month = 4;
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select April Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "May")
                            {
                                String SelectDate, Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 40]);
                                int Month = 5;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select May Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Jun")
                            {
                                String SelectDate, Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 41]);
                                int Month = 6;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select June Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Jul")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 42]);
                                int Month = 7;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select July Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Aug")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 43]);
                                int Month = 8;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Augest Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Sep")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 44]);
                                int Month = 9;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Septemper Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Oct")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 45]);
                                int Month = 10;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select October Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Nov")
                            {
                                String SelectDate,Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 46]);
                                int Month = 11;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select November Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Dec")
                            {
                                String SelectDate, Year="";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 47]);
                                int Month = 12;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {                                    
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select December Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                        }

                    }
                    else if (TxtSchedule.Text == "Quarterly")
                    {
                        //if (txtyear.Text == Convert.ToString(SW.STGenAccYear().Substring(5, 4)))
                        //{
                        String SelectDate;
                        int SelectMonth;
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 36])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                            {
                                int Month = 3;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if (Month >= SelectMonth)
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Fourth Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 37])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);

                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                            //if ((txtyear.Text == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text == Convert.ToString(SW.STGenAccYear().Substring(5, 4))))                                
                            {
                                int Month = 6;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if ((Month >= SelectMonth) && (SelectMonth > 3))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select First Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 38])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 38]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                            {
                                int Month = 9;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if ((Month >= SelectMonth) && (SelectMonth > 6))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Second Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                       if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 39])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 39]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                            {
                                int Month = 12;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if ((Month >= SelectMonth) && (SelectMonth > 9))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Third Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }

                        //}

                    }
                    else if (TxtSchedule.Text == "Halferly")
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 36])))
                        {
                            String SelectDate;
                            int SelectMonth;
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            if (((SelectMonth <= 9) && (SelectMonth > 3)) && SelectMonth != 0)
                            {
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    //SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                                    int Month = 9;
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if ((SelectMonth < 10) && (SelectMonth > 3))
                                        {
                                            if (Month >= SelectMonth)
                                            {

                                            }
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select First Half Yearly Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select First Half Yearly Date", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if ((!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]))))
                        {
                            String SelectDate;
                            int SelectMonth;
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            if (SelectMonth <= 3 && SelectMonth != 0)
                            {
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))))
                                {

                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    Date = Convert.ToDateTime(SelectDate);
                                    Year = Date.Year.ToString();
                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    int Month = 3;
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month >= SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Second Half Yearly Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }                            
                            else if (((SelectMonth <= 12) && (SelectMonth > 9)) && (SelectMonth != 0))
                            {
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {

                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    Date = Convert.ToDateTime(SelectDate);
                                    Year = Date.Year.ToString();
                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    int Month = 12;
                                    if ((SelectMonth <= 12) && (SelectMonth > 9))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month >= SelectMonth)
                                            {
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select Second Half Yearly Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }                                                       
                            else
                            {
                                MessageBox.Show("Please Select Second Half Yearly Date", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }

                        }
                    }

                }

            }
        }

        private void FlxGrdMacMainSch_Validated(object sender, EventArgs e)
        {
            int SelectRow = FlxGrdMacMainSch.Row;           
            if (FlxGrdMacMainSch.ColSel > 4)
            {
                if (TxtSchedule.Text != "Daily")
                {
                    if (TxtSchedule.Text == "Weekly")
                    {
                        Calendar calendar = CultureInfo.CurrentCulture.Calendar;
                        int Month = cbomonth.SelectedIndex + 1;
                        int SlectCol = FlxGrdMacMainSch.ColSel;
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, SlectCol])))
                        {
                            if ((string)FlxGrdMacMainSch[0, SlectCol] == "1st Week")
                            {
                                String SelectDate;
                                int SelectMonth;
                                String Year = "";
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                                DateTime First = new DateTime();
                                First = Convert.ToDateTime(SelectDate);
                                Year = First.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 1;
                                                if (SelectValue == GetWeekNumber(First))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select First Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 1;
                                                if (SelectValue == GetWeekNumber(First))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select First Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }

                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "2nd Week")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                DateTime Second = new DateTime();
                                Second = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 37]);
                                Year = Second.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 2;
                                                if (SelectValue == GetWeekNumber(Second))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Second Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 2;
                                                if (SelectValue == GetWeekNumber(Second))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Second Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }

                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "3rd Week")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 38]);
                                DateTime Third = new DateTime();
                                Third = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 38]);
                                Year = Third.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 3;
                                                if (SelectValue == GetWeekNumber(Third))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Third Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 3;
                                                if (SelectValue == GetWeekNumber(Third))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Third Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }

                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "4th Week")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 39]);
                                DateTime Fourth = new DateTime();
                                Fourth = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 39]);
                                Year = Fourth.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {

                                                int SelectValue = 4;
                                                if (SelectValue == GetWeekNumber(Fourth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fourth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }

                                }

                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {

                                                int SelectValue = 4;
                                                if (SelectValue == GetWeekNumber(Fourth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fourth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "5th Week")
                            {
                                String SelectDate, Year;
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 40]);
                                DateTime Fifth = new DateTime();
                                Fifth = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 40]);
                                Year = Fifth.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 5;
                                                int b = GetWeekNumber(Fifth);
                                                if (SelectValue == GetWeekNumber(Fifth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fifth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 5;
                                                int b = GetWeekNumber(Fifth);
                                                if (SelectValue == GetWeekNumber(Fifth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Fifth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }

                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "6th Week")
                            {
                                String SelectDate, Year;
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 41]);
                                DateTime Sixth = new DateTime();
                                Sixth = Convert.ToDateTime(FlxGrdMacMainSch[SelectRow, 41]);
                                Year = Sixth.Year.ToString();
                                if (cbomonth.Text == "Jan" || cbomonth.Text == "Feb" || cbomonth.Text == "Mar")
                                {
                                    if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 6;
                                                int b = GetWeekNumber(Sixth);
                                                if (SelectValue == GetWeekNumber(Sixth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Sixth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                                else if (!String.IsNullOrEmpty(cbomonth.Text) && (cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                                {
                                    if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month == SelectMonth)
                                            {
                                                int SelectValue = 6;
                                                int b = GetWeekNumber(Sixth);
                                                if (SelectValue == GetWeekNumber(Sixth))
                                                {

                                                }
                                                else
                                                {
                                                    MessageBox.Show("Please Select Sixth Week Date", SW.strCompanyName);
                                                    int Row = FlxGrdMacMainSch.RowSel;
                                                    int Col = FlxGrdMacMainSch.ColSel;
                                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                                }
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select '" + cbomonth.Text + "' Month Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Correct Year", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }

                        }

                    }

                    else if (TxtSchedule.Text == "Monthly")
                    {
                        Calendar calendar = CultureInfo.CurrentCulture.Calendar;
                        int SlectCol = FlxGrdMacMainSch.ColSel;
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, SlectCol])))
                        {
                            if (((string)FlxGrdMacMainSch[0, SlectCol] == "Jan"))
                            {
                                String SelectDate, Year = "";
                                int Month = 1;
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {

                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select January Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Feb")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                int Month = 2;
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select February Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Mar")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 38]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                int Month = 3;
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select March Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Apr")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 39]);
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                int Month = 4;
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select April Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "May")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 40]);
                                int Month = 5;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select May Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Jun")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 41]);
                                int Month = 6;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select June Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Jul")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 42]);
                                int Month = 7;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select July Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Aug")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 43]);
                                int Month = 8;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Augest Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Sep")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 44]);
                                int Month = 9;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Septemper Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Oct")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 45]);
                                int Month = 10;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select October Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Nov")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 46]);
                                int Month = 11;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select November Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if ((string)FlxGrdMacMainSch[0, SlectCol] == "Dec")
                            {
                                String SelectDate, Year = "";
                                int SelectMonth;
                                SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 47]);
                                int Month = 12;
                                Year = Convert.ToDateTime(SelectDate).Year.ToString();
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month == SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select December Month Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }

                        }

                    }
                    else if (TxtSchedule.Text == "Quarterly")
                    {
                        //if (txtyear.Text == Convert.ToString(SW.STGenAccYear().Substring(5, 4)))
                        //{
                        String SelectDate;
                        int SelectMonth;
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 36])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))) && (txtyear.Text.Substring(5, 4) == Year))
                            {
                                int Month = 3;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if (Month >= SelectMonth)
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Fourth Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 37])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);

                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                            //if ((txtyear.Text == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text == Convert.ToString(SW.STGenAccYear().Substring(5, 4))))                                
                            {
                                int Month = 6;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if ((Month >= SelectMonth) && (SelectMonth > 3))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select First Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 38])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 38]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                            {
                                int Month = 9;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if ((Month >= SelectMonth) && (SelectMonth > 6))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Second Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 39])))
                        {
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 39]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                            {
                                int Month = 12;
                                if (!String.IsNullOrEmpty(SelectDate))
                                {
                                    SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                    if ((Month >= SelectMonth) && (SelectMonth > 9))
                                    {
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please Select Third Quarter Date", SW.strCompanyName);
                                        int Row = FlxGrdMacMainSch.RowSel;
                                        int Col = FlxGrdMacMainSch.ColSel;
                                        FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                    }
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }

                        //}

                    }
                    else if (TxtSchedule.Text == "Halferly")
                    {
                        if (!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 36])))
                        {
                            String SelectDate;
                            int SelectMonth;
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            if (((SelectMonth <= 9) && (SelectMonth > 3)) && SelectMonth != 0)
                            {
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {
                                    //SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 36]);
                                    int Month = 9;
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if ((SelectMonth < 10) && (SelectMonth > 3))
                                        {
                                            if (Month >= SelectMonth)
                                            {

                                            }
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select First Half Yearly Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(0, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select First Half Yearly Date", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }
                        }
                        if ((!String.IsNullOrEmpty(Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]))))
                        {
                            String SelectDate;
                            int SelectMonth;
                            SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                            DateTime Date = new DateTime();
                            Date = Convert.ToDateTime(SelectDate);
                            String Year = Date.Year.ToString();
                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                            if (SelectMonth <= 3 && SelectMonth != 0)
                            {
                                if ((txtyear.Text.Substring(5, 4) == Convert.ToString(SW.STGenAccYear().Substring(5, 4))))
                                {

                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    Date = Convert.ToDateTime(SelectDate);
                                    Year = Date.Year.ToString();
                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    int Month = 3;
                                    if (!String.IsNullOrEmpty(SelectDate))
                                    {
                                        SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                        if (Month >= SelectMonth)
                                        {
                                        }
                                        else
                                        {
                                            MessageBox.Show("Please Select Second Half Yearly Date", SW.strCompanyName);
                                            int Row = FlxGrdMacMainSch.RowSel;
                                            int Col = FlxGrdMacMainSch.ColSel;
                                            FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else if (((SelectMonth <= 12) && (SelectMonth > 9)) && (SelectMonth != 0))
                            {
                                if ((txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4))) && (txtyear.Text.Substring(0, 4) == Year))
                                {

                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    Date = Convert.ToDateTime(SelectDate);
                                    Year = Date.Year.ToString();
                                    SelectDate = Convert.ToString(FlxGrdMacMainSch[SelectRow, 37]);
                                    int Month = 12;
                                    if ((SelectMonth <= 12) && (SelectMonth > 9))
                                    {
                                        if (!String.IsNullOrEmpty(SelectDate))
                                        {
                                            SelectMonth = Convert.ToInt32(SelectDate.Substring(3, 2));
                                            if (Month >= SelectMonth)
                                            {
                                            }
                                            else
                                            {
                                                MessageBox.Show("Please Select Second Half Yearly Date", SW.strCompanyName);
                                                int Row = FlxGrdMacMainSch.RowSel;
                                                int Col = FlxGrdMacMainSch.ColSel;
                                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("Please Select " + Convert.ToString(SW.STGenAccYear().Substring(5, 4)) + " Year", SW.strCompanyName);
                                    int Row = FlxGrdMacMainSch.RowSel;
                                    int Col = FlxGrdMacMainSch.ColSel;
                                    FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                                }
                            }
                            else
                            {
                                MessageBox.Show("Please Select Second Half Yearly Date", SW.strCompanyName);
                                int Row = FlxGrdMacMainSch.RowSel;
                                int Col = FlxGrdMacMainSch.ColSel;
                                FlxGrdMacMainSch.Clear(ClearFlags.Content, Row, Col);
                            }

                        }
                    }

                }

            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                int Rowcount = FlxGrdMacMainSch.Rows.Count;
                FlxGrdMacMainSch.Rows.Count = Rowcount;
                //FlxGrdMacMainSch.Rows.Count = 1;
                for (int i = 4; i <= 47; i++)
                {
                    FlxGrdMacMainSch.Cols[i + 1].Visible = false;
                }
                if (Convert.ToString(TxtSchedule.Text) == "" || Convert.ToString(TxtSchedule.Text) == null)
                {
                    MessageBox.Show("Select Schedule", SW.strCompanyName);
                    TxtSchedule.Focus();
                    return;
                }
                if (Convert.ToString(TxtSchedule.Text) == "Daily" || Convert.ToString(TxtSchedule.Text) == "Weekly")
                {
                    if (String.IsNullOrEmpty(Convert.ToString(cbomonth.Text)))
                    {
                        MessageBox.Show("Select Month", SW.strCompanyName);
                        cbomonth.Focus();
                        return;
                    }
                }
                if (txtyear.Text == "")
                {
                    MessageBox.Show("Enter Year", SW.strCompanyName);
                    txtyear.Focus();
                    return;
                }
                else
                {
                    string com;
                    com = TxtSchedule.Text;
                    DataSet ds = new DataSet();
                    if (TxtSchedule.Text == "Daily")
                    {
                        if ((cbomonth.Text == "Jan" || cbomonth.Text == "Feb") || (cbomonth.Text == "Mar"))
                        {
                            if (txtyear.Text.Substring(0, 4) != Convert.ToString(SW.STGenAccYear().Substring(5, 4)))
                            {
                                MessageBox.Show("Please Process Correct Year", SW.strCompanyName);
                            }
                            else
                            {
                                int count = 0;
                                ds = BL.MachMainselectDs("DailyCount", "", TxtMachiNo.Text, TxtSchedule.Text, cbomonth.SelectedItem.ToString(), txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                                String DailyCount = "";
                                DailyCount = ds.Tables[0].Rows[0]["DailyCount"].ToString();
                                count = Convert.ToInt32(DailyCount);
                                if (count > 0)
                                {
                                    MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                                }
                                else
                                {
                                    DateTime d = new DateTime();

                                    string date = "01" + " " + cbomonth.Text + " " + txtyear.Text.Substring(0, 4);

                                    DateTime dt = new DateTime();
                                    dt = Convert.ToDateTime(date.ToString());
                                    int month = dt.Month;
                                    int day = dt.Day;
                                    if (month == 1 || month == 3 || month == 5 || month == 7 || month == 8 || month == 10 || month == 12)
                                    {
                                        DisplayHeaderTable();

                                        for (int i = day; i <= 31; i++)
                                        {
                                            FlxGrdMacMainSch.Cols[i + 4].Visible = true;
                                            date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                            FlxGrdMacMainSch.Cols[i + 4].Caption = date.ToString();
                                        }

                                    }
                                    if (month == 2)
                                    {
                                        DisplayHeaderTable();
                                        int r;
                                        r = Convert.ToInt16(txtyear.Text.Substring(0, 4)) % 4;
                                        if (r == 0)
                                        {
                                            for (int i = day; i <= 29; i++)
                                            {
                                                FlxGrdMacMainSch.Cols[i + 5].Visible = true;
                                                date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                                FlxGrdMacMainSch.Cols[i + 5].Caption = date.ToString();
                                            }
                                        }
                                        else
                                        {
                                            for (int i = day; i <= 28; i++)
                                            {
                                                FlxGrdMacMainSch.Cols[i + 4].Visible = true;
                                                date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                                FlxGrdMacMainSch.Cols[i + 4].Caption = date.ToString();
                                            }
                                        }
                                    }
                                    if (month == 4 || month == 6 || month == 9 || month == 11)
                                    {
                                        DisplayHeaderTable();
                                        for (int i = day; i <= 30; i++)
                                        {
                                            FlxGrdMacMainSch.Cols[i + 5].Visible = true;
                                            date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                            FlxGrdMacMainSch.Cols[i + 5].Caption = date.ToString();
                                        }
                                    }
                                }
                            }
                        }
                        else if ((!String.IsNullOrEmpty(cbomonth.Text) || cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                        {
                            if (txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4)))
                            {
                                int count = 0;
                                ds = BL.MachMainselectDs("DailyCount", "", TxtMachiNo.Text, TxtSchedule.Text, cbomonth.SelectedItem.ToString(), txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                                String DailyCount = "";
                                DailyCount = ds.Tables[0].Rows[0]["DailyCount"].ToString();
                                count = Convert.ToInt32(DailyCount);
                                if (count > 0)
                                {
                                    MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                                }
                                else
                                {
                                    DateTime d = new DateTime();

                                    string date = "01" + " " + cbomonth.Text + " " + txtyear.Text.Substring(0, 4);

                                    DateTime dt = new DateTime();
                                    dt = Convert.ToDateTime(date.ToString());
                                    int month = dt.Month;
                                    int day = dt.Day;
                                    if (month == 1 || month == 3 || month == 5 || month == 7 || month == 8 || month == 10 || month == 12)
                                    {
                                        DisplayHeaderTable();

                                        for (int i = day; i <= 31; i++)
                                        {
                                            FlxGrdMacMainSch.Cols[i + 4].Visible = true;
                                            date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                            FlxGrdMacMainSch.Cols[i + 4].Caption = date.ToString();
                                        }

                                    }
                                    if (month == 2)
                                    {
                                        DisplayHeaderTable();
                                        int r;
                                        r = Convert.ToInt16(txtyear.Text) % 4;
                                        if (r == 0)
                                        {
                                            for (int i = day; i <= 29; i++)
                                            {
                                                FlxGrdMacMainSch.Cols[i + 5].Visible = true;
                                                date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                                FlxGrdMacMainSch.Cols[i + 5].Caption = date.ToString();
                                            }
                                        }
                                        else
                                        {
                                            for (int i = day; i <= 28; i++)
                                            {
                                                FlxGrdMacMainSch.Cols[i + 4].Visible = true;
                                                date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                                FlxGrdMacMainSch.Cols[i + 4].Caption = date.ToString();
                                            }
                                        }
                                    }
                                    if (month == 4 || month == 6 || month == 9 || month == 11)
                                    {
                                        DisplayHeaderTable();
                                        for (int i = day; i <= 30; i++)
                                        {
                                            FlxGrdMacMainSch.Cols[i + 5].Visible = true;
                                            date = i + "/" + dt.Month + "/" + txtyear.Text.Substring(0, 4);
                                            FlxGrdMacMainSch.Cols[i + 5].Caption = date.ToString();
                                        }
                                    }
                                }
                            }
                        }
                    }
                    else if (TxtSchedule.Text == "Weekly")
                    {
                        if ((cbomonth.Text == "Jan" || cbomonth.Text == "Feb") || (cbomonth.Text == "Mar"))
                        {
                            if (txtyear.Text.Substring(5, 4) != Convert.ToString(SW.STGenAccYear().Substring(5, 4)))
                            {
                                MessageBox.Show("Please Process Correct Year", SW.strCompanyName);
                            }
                            else
                            {
                                DateTime d = new DateTime();
                                int count = 0;
                                ds = BL.MachMainselectDs("WeeklyCount", "", TxtMachiNo.Text, TxtSchedule.Text, cbomonth.SelectedItem.ToString(), txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                                String DailyCount = "";
                                DailyCount = ds.Tables[0].Rows[0]["WeeklyCount"].ToString();
                                count = Convert.ToInt32(DailyCount);
                                if (count > 0)
                                {
                                    MessageBox.Show("This Week already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                                }
                                else
                                {
                                    string date = "01" + " " + cbomonth.Text + " " + txtyear.Text.Substring(0, 4);

                                    DateTime dt = new DateTime();
                                    dt = Convert.ToDateTime(date.ToString());
                                    int month = dt.Month;
                                    int day = dt.Day;
                                    string mth = "";
                                    if (month == 1 || month == 3 || month == 5 || month == 7 || month == 8 || month == 10 || month == 12)
                                    {
                                        DisplayHeaderTable();
                                        int j = 35;
                                        //for (int i = day; i <= 31; i++)
                                        //{
                                        int i = day;
                                        while (i <= 36)
                                        {
                                            if (j >= 35)
                                            {
                                                FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                switch (i)
                                                {
                                                    case 1:
                                                        mth = "1st Week";
                                                        break;
                                                    case 8:
                                                        mth = "2nd Week";
                                                        break;
                                                    case 15:
                                                        mth = "3rd Week";
                                                        break;
                                                    case 22:
                                                        mth = "4th Week";
                                                        break;
                                                    case 29:
                                                        mth = "5th Week";
                                                        break;
                                                    case 36:
                                                        mth = "6th Week";
                                                        break;
                                                }
                                                FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                            }
                                            i = i + 7;
                                            j++;
                                        }
                                    }
                                    if (month == 2)
                                    {
                                        DisplayHeaderTable();
                                        int r;
                                        r = Convert.ToInt16(txtyear.Text.Substring(0, 4)) % 4;
                                        if (r == 0)
                                        {
                                            int j = 35;
                                            //for (int i = day; i <= 29; i++)
                                            //{
                                            int i = day;
                                            while (i <= 29)
                                            {
                                                if (j >= 35)
                                                {
                                                    FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                    date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                    switch (i)
                                                    {
                                                        case 1:
                                                            mth = "1st Week";
                                                            break;
                                                        case 8:
                                                            mth = "2nd Week";
                                                            break;
                                                        case 15:
                                                            mth = "3rd Week";
                                                            break;
                                                        case 22:
                                                            mth = "4th Week";
                                                            break;
                                                        case 29:
                                                            mth = "5th Week";
                                                            break;
                                                    }
                                                    FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                                }
                                                i = i + 7;
                                                j++;
                                            }
                                        }
                                        else
                                        {
                                            int j = 35;
                                            //for (int i = day; i <= 28; i++)
                                            int i = day;
                                            while (i <= 28)
                                            {
                                                if (j >= 35)
                                                {
                                                    FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                    date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                    switch (i)
                                                    {
                                                        case 1:
                                                            mth = "1st Week";
                                                            break;
                                                        case 8:
                                                            mth = "2nd Week";
                                                            break;
                                                        case 15:
                                                            mth = "3rd Week";
                                                            break;
                                                        case 22:
                                                            mth = "4th Week";
                                                            break;
                                                        case 29:
                                                            mth = "5th Week";
                                                            break;
                                                    }
                                                    FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                                }
                                                i = i + 7;
                                                j++;
                                            }
                                        }
                                    }
                                    if (month == 4 || month == 6 || month == 9 || month == 11)
                                    {
                                        DisplayHeaderTable();
                                        int j = 35;
                                        //for (int i = day; i <= 30; i++)
                                        //{
                                        int i = day;
                                        while (i <= 30)
                                        {
                                            if (j >= 35)
                                            {
                                                FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                switch (i)
                                                {
                                                    case 1:
                                                        mth = "1st Week";
                                                        break;
                                                    case 8:
                                                        mth = "2nd Week";
                                                        break;
                                                    case 15:
                                                        mth = "3rd Week";
                                                        break;
                                                    case 22:
                                                        mth = "4th Week";
                                                        break;
                                                    case 29:
                                                        mth = "5th Week";
                                                        break;
                                                }
                                                FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                            }
                                            i = i + 7;
                                            j++;
                                        }
                                        //for (int i = day; i <= 30; i++)
                                        //{
                                        //    FlxGrdMacMainSch.Columns[i + 1].Visible = true;
                                        //    date = i + "/" + dt.Month + "/" + txtyear.Text;
                                        //    FlxGrdMacMainSch.Columns[i + 1].Caption = date.ToString();
                                        //    i = i + 6;
                                        //}
                                    }
                                }
                            }
                        }
                        else if ((!String.IsNullOrEmpty(cbomonth.Text) || cbomonth.Text != "Jan" || cbomonth.Text != "Feb" || cbomonth.Text != "Mar"))
                        {
                            if (txtyear.Text.Substring(0, 4) == Convert.ToString(SW.STGenAccYear().Substring(0, 4)))
                            {
                                DateTime d = new DateTime();
                                int count = 0;
                                ds = BL.MachMainselectDs("WeeklyCount", "", TxtMachiNo.Text, TxtSchedule.Text, cbomonth.SelectedItem.ToString(), txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                                String DailyCount = "";
                                DailyCount = ds.Tables[0].Rows[0]["WeeklyCount"].ToString();
                                count = Convert.ToInt32(DailyCount);
                                if (count > 0)
                                {
                                    MessageBox.Show("This Week already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                                }
                                else
                                {
                                    string date = "01" + " " + cbomonth.Text + " " + txtyear.Text.Substring(0, 4);

                                    DateTime dt = new DateTime();
                                    dt = Convert.ToDateTime(date.ToString());
                                    int month = dt.Month;
                                    int day = dt.Day;
                                    string mth = "";
                                    if (month == 1 || month == 3 || month == 5 || month == 7 || month == 8 || month == 10 || month == 12)
                                    {
                                        DisplayHeaderTable();
                                        int j = 35;
                                        //for (int i = day; i <= 31; i++)
                                        //{
                                        int i = day;
                                        while (i <= 36)
                                        {
                                            if (j >= 35)
                                            {
                                                FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                switch (i)
                                                {
                                                    case 1:
                                                        mth = "1st Week";
                                                        break;
                                                    case 8:
                                                        mth = "2nd Week";
                                                        break;
                                                    case 15:
                                                        mth = "3rd Week";
                                                        break;
                                                    case 22:
                                                        mth = "4th Week";
                                                        break;
                                                    case 29:
                                                        mth = "5th Week";
                                                        break;
                                                    case 36:
                                                        mth = "6th Week";
                                                        break;
                                                }
                                                FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                            }
                                            i = i + 7;
                                            j++;
                                        }
                                    }
                                    if (month == 2)
                                    {
                                        DisplayHeaderTable();
                                        int r;
                                        r = Convert.ToInt16(txtyear.Text.Substring(0, 4)) % 4;
                                        if (r == 0)
                                        {
                                            int j = 35;
                                            //for (int i = day; i <= 29; i++)
                                            //{
                                            int i = day;
                                            while (i <= 29)
                                            {
                                                if (j >= 35)
                                                {
                                                    FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                    date = 1 + "/" + i + "/" + txtyear.Text;
                                                    switch (i)
                                                    {
                                                        case 1:
                                                            mth = "1st Week";
                                                            break;
                                                        case 8:
                                                            mth = "2nd Week";
                                                            break;
                                                        case 15:
                                                            mth = "3rd Week";
                                                            break;
                                                        case 22:
                                                            mth = "4th Week";
                                                            break;
                                                        case 29:
                                                            mth = "5th Week";
                                                            break;
                                                    }
                                                    FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                                }
                                                i = i + 7;
                                                j++;
                                            }
                                        }
                                        else
                                        {
                                            int j = 35;
                                            //for (int i = day; i <= 28; i++)
                                            int i = day;
                                            while (i <= 28)
                                            {
                                                if (j >= 35)
                                                {
                                                    FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                    date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                    switch (i)
                                                    {
                                                        case 1:
                                                            mth = "1st Week";
                                                            break;
                                                        case 8:
                                                            mth = "2nd Week";
                                                            break;
                                                        case 15:
                                                            mth = "3rd Week";
                                                            break;
                                                        case 22:
                                                            mth = "4th Week";
                                                            break;
                                                        case 29:
                                                            mth = "5th Week";
                                                            break;
                                                    }
                                                    FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                                }
                                                i = i + 7;
                                                j++;
                                            }
                                        }
                                    }
                                    if (month == 4 || month == 6 || month == 9 || month == 11)
                                    {
                                        DisplayHeaderTable();
                                        int j = 35;
                                        //for (int i = day; i <= 30; i++)
                                        //{
                                        int i = day;
                                        while (i <= 30)
                                        {
                                            if (j >= 35)
                                            {
                                                FlxGrdMacMainSch.Cols[j + 1].Visible = true;
                                                date = 1 + "/" + i + "/" + txtyear.Text.Substring(0, 4);
                                                switch (i)
                                                {
                                                    case 1:
                                                        mth = "1st Week";
                                                        break;
                                                    case 8:
                                                        mth = "2nd Week";
                                                        break;
                                                    case 15:
                                                        mth = "3rd Week";
                                                        break;
                                                    case 22:
                                                        mth = "4th Week";
                                                        break;
                                                    case 29:
                                                        mth = "5th Week";
                                                        break;
                                                }
                                                FlxGrdMacMainSch.Cols[j + 1].Caption = mth.ToString();
                                            }
                                            i = i + 7;
                                            j++;
                                        }
                                        //for (int i = day; i <= 30; i++)
                                        //{
                                        //    FlxGrdMacMainSch.Columns[i + 1].Visible = true;
                                        //    date = i + "/" + dt.Month + "/" + txtyear.Text;
                                        //    FlxGrdMacMainSch.Columns[i + 1].Caption = date.ToString();
                                        //    i = i + 6;
                                        //}
                                    }
                                }

                            }
                            else
                            {
                                MessageBox.Show("Please Process Correct Year", SW.strCompanyName);
                            }
                        }
                    }
                    if (TxtSchedule.Text == "Monthly")
                    {

                        ds = BL.MachMainselectDs("MonthlyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                        int Count = 0;
                        String MonthlyCount = "";
                        MonthlyCount = ds.Tables[0].Rows[0]["MonthlyCount"].ToString();
                        Count = Convert.ToInt32(MonthlyCount);
                        if (Count > 0)
                        {
                            MessageBox.Show("This Month already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        }
                        else
                        {
                            DateTime d = new DateTime();
                            DisplayHeaderTable();
                            string date;
                            string month = "";
                            int i = 35;
                            for (int j = 1; j <= 12; j++)
                            {
                                if (i >= 35)
                                {
                                    FlxGrdMacMainSch.Cols[i + 1].Visible = true;
                                    date = 1 + "/" + j + "/" + txtyear.Text.Substring(0, 4);
                                    switch (j)
                                    {
                                        case 1:
                                            month = "Jan";
                                            break;
                                        case 2:
                                            month = "Feb";
                                            break;
                                        case 3:
                                            month = "Mar";
                                            break;
                                        case 4:
                                            month = "Apr";
                                            break;
                                        case 5:
                                            month = "May";
                                            break;
                                        case 6:
                                            month = "Jun";
                                            break;
                                        case 7:
                                            month = "Jul";
                                            break;
                                        case 8:
                                            month = "Aug";
                                            break;
                                        case 9:
                                            month = "Sep";
                                            break;
                                        case 10:
                                            month = "Oct";
                                            break;
                                        case 11:
                                            month = "Nov";
                                            break;
                                        case 12:
                                            month = "Dec";
                                            break;
                                    }
                                    FlxGrdMacMainSch.Cols[i + 1].Caption = month.ToString();
                                }
                                i++;
                            }
                        }

                    }

                    if (TxtSchedule.Text == "Quarterly")
                    {
                        ds = BL.MachMainselectDs("QuartelyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                        int Count = 0;
                        String MonthlyCount = "";
                        MonthlyCount = ds.Tables[0].Rows[0]["QuartelyCount"].ToString();
                        Count = Convert.ToInt32(MonthlyCount);
                        if (Count > 0)
                        {
                            MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        }
                        else
                        {
                            DateTime d = new DateTime();
                            DisplayHeaderTable();
                            string date;
                            int i = 35;
                            int j = 1;
                            while (j <= 12)
                            {
                                if (i >= 35)
                                {
                                    FlxGrdMacMainSch.Cols[i + 1].Visible = true;
                                    date = 1 + "/" + j + "/" + txtyear.Text.Substring(0, 4);
                                    string month = "";
                                    switch (j)
                                    {                                        
                                        case 1:
                                            month = "Jan-Mar";
                                            break;
                                        case 4:
                                            month = "Apr-Jun";
                                            break;
                                        case 7:
                                            month = "Jul-Sep";
                                            break;
                                        case 10:
                                            month = "Oct-Dec";
                                            break;                                        
                                    }
                                    FlxGrdMacMainSch.Cols[i + 1].Caption = month.ToString();
                                }
                                i++;
                                j = j + 3;
                            }
                            //}
                        }
                    }
                    if (TxtSchedule.Text == "Halferly")
                    {
                        ds = BL.MachMainselectDs("HalferlyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                        int Count = 0;
                        String MonthlyCount = "";
                        MonthlyCount = ds.Tables[0].Rows[0]["HalferlyCount"].ToString();
                        Count = Convert.ToInt32(MonthlyCount);
                        if (Count > 0)
                        {
                            MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        }
                        else
                        {
                            DateTime d = new DateTime();
                            DisplayHeaderTable();
                            string date;
                            string month = "";
                            int i = 35;
                            //for (int j = 1; j <= 12; j++)
                            int j = 1;
                            while (j <= 12)
                            {
                                if (i >= 35)
                                {
                                    FlxGrdMacMainSch.Cols[i + 1].Visible = true;
                                    date = 1 + "/" + j + "/" + txtyear.Text.Substring(0, 4);
                                    switch (j)
                                    {                                        
                                        case 1:
                                            month = "Apr-Sep";
                                            break;
                                        case 7:
                                            month = "Oct-Mar";
                                            break;                                        
                                    }
                                    FlxGrdMacMainSch.Cols[i + 1].Caption = month.ToString();
                                }
                                i++;
                                j = j + 6;
                            }
                        }
                    }
                    if (TxtSchedule.Text == "Yearly")
                    {
                        ds = BL.MachMainselectDs("YearlyCount", "", TxtMachiNo.Text, TxtSchedule.Text, "", txtyear.Text.Substring(0, 4), MaintenCategory, TxtMainType.Text);
                        int Count = 0;
                        String MonthlyCount = "";
                        MonthlyCount = ds.Tables[0].Rows[0]["YearlyCount"].ToString();
                        Count = Convert.ToInt32(MonthlyCount);
                        if (Count > 0)
                        {
                            MessageBox.Show("This Schedule already Processed", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Stop);
                        }
                        else
                        {
                            DisplayHeaderTable();
                            FlxGrdMacMainSch.Cols[36].Visible = true;
                            FlxGrdMacMainSch.Cols[36].Caption = txtyear.Text.Substring(0, 4);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void SFlxGrdMainSch_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(SFlxGrdMainSch);
            SFlxGrdMainSch.Select(1, 1);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            txtenqdate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(txtenqdate.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(txtenqdate.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                txtenqdate.Text = "";
                MessageBox.Show("Date Should be with The current Accounting year", SW.strCompanyName);
            }
        }


    }
}

      