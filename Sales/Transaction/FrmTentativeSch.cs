using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmTentativeSch : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        String StrAction, ErrorResult;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string StrErrorResult;
        bool blnFlag = false;
        bool vali = true;
        bool blnFlag1 = false;
        bool vali1 = true;
                  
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
        public FrmTentativeSch()
        {
            InitializeComponent();
        }

        private void FrmTentativeSch_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Tentative Schedule");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            SW.SWRowHeaderNocomp(GrdTenSch);
            SW.SWRowHeaderNocomp(GrdTenSch);
            TxtSchDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            new FormBorderizer(this.Controls);
            //FillGrid("FillGrid");
            //CmbPageSize.SelectedIndex = 0;
            //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            //FillGrid("FillGrid1");
            //TxtPageNo.Text = "1";
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
            WaterMark();
            GrdTenSch.Cols[3].Editor = this.textBox1;
            DateTime Month= DateTime.Now;
            CmbMonth.Text = Month.ToString("MMM");
            DateTime Year = DateTime.Now;
            SchYear.Text = Year.ToString("yyyy");
        }
        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode(" Tbl_TentativeSchHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
            TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            TxtScheduleNo.Text = TmpInc + "/" + MdlAuto.StrAccYear;
            TxtSchDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtIncMat.Text = TmpInc;
        }
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = "";
            if (StrAction == "Update")
            {
                com = TxtScheduleNo.Text;
            }
            else
            {
                com = TxtLocationCode.Text + TxtScheduleNo.Text;
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TenScheduleNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("partName", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScheduleQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));
            for (int i = 0; i < GrdTenSch.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                GrdTenSch[i + 1, 6] = Convert.ToString(com);
                DRow["TenScheduleNo"] = GrdTenSch[i + 1, 6];
                DRow["PartNo"] = Convert.ToString(GrdTenSch[i + 1, 1]);
                DRow["PartName"] = Convert.ToString(GrdTenSch[i + 1, 3]);
                DRow["ScheduleQty"] = Convert.ToString(GrdTenSch[i + 1, 4]);
                DRow["Uom"] = Convert.ToString(GrdTenSch[i + 1, 5]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DRow["UserId"] = Convert.ToString(GrdTenSch[i + 1, 8]);
                DRow["EntryDatetime"] = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtInsert = BL.TenTativeSchedule(com.ToString(), TxtIncMat.Text, TxtAccYear.Text,
            TxtCustCode.Text, CmbMonth.Text,SchYear.Text, TxtRemarks.Text,Type, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), DtAllocate,TxtLocationCode.Text);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdTenSch.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Tentative Schedule");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("FillGrid");
                GrdTenSch.Rows.Count = 2;
                TxtCustCode.Focus();
                DateTime Month = DateTime.Now;
                CmbMonth.Text = Month.ToString("MMM");
                DateTime Year = DateTime.Now;
                SchYear.Text = Year.ToString("yyyy");
            }

            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid(string Event)
        {
            //FlexEditSch.Rows.Count = 1;
            if (Event == "FillGrid")
            {
                dt = BL.SelectTenSch("FillGrid", "", MdlAuto.StrAccYear, "", "", "", "", "","");
            }

            if (Event == "Get")
            {
                dt = BL.SelectTenSch("Get", TxtSScheduleNo.Text, MdlAuto.StrAccYear,"",TxtFrom.Text, TxtTo.Text, "","", TxtSPartNo.Text);

            }
            else if (Event == "FillGrid1")
            {
                dt = BL.SelectTenSch("FillGrid1", TxtSScheduleNo.Text, MdlAuto.StrAccYear, "", TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text, TxtSPartNo.Text);
            }

            FillData(dt, Event);
        }

        private void FillData(DataTable FillDt, String Event)
        {
            try
            {
                //FlexEditSch.Rows.Count = 1;
                int row = FillDt.Rows.Count;
                if (row > 0)
                {
                    FlexEditSch.DataSource = FillDt;
                    SW.SWRowHeaderNocomp(FlexEditSch);
                }
                else
                {
                    FlexEditSch.DataSource = FillDt;
                    FlexEditSch.Refresh();
                }

                  /*  for (int i = 0; i < row; i++)
                    {
                        FlexEditSch.Rows.Add();
                        if (Event == "FillGrid1")
                        {
                            FlexEditSch[i + 1, 0] = FillDt.Rows[i]["RowNumber"].ToString();
                        }
                        FlexEditSch[i + 1, 1] = FillDt.Rows[i]["TenScheduleNo"].ToString();
                        FlexEditSch[i + 1, 2] = Convert.ToDateTime(FillDt.Rows[i]["EntryDatetime"]).ToString("dd/MM/yyyy");
                        FlexEditSch[i + 1, 3] = FillDt.Rows[i]["PartNo"].ToString();
                        FlexEditSch[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_ItemHD", "ItemCode", Convert.ToString(FlexEditSch[i + 1, 3]));
                    }*/
                

                //if (Event != "FillGrid1")
                //{
                //    SW.SWRowHeaderNocomp(FlexEditSch);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Emp()
        {
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
            if (TxtSScheduleNo.Text == "Press F1 For Choose")
            {
                TxtSScheduleNo.Text = "";
            }
        }

        private void WaterMark()
        {
            TxtSPartNo.ForeColor = Color.LightGray;
            TxtSPartNo.Text = "Press F1 For Choose";
            this.TxtSPartNo.Leave += new System.EventHandler(this.TxtSPartNo_Leave);
            this.TxtSPartNo.Enter += new System.EventHandler(this.TxtSPartNo_Enter);

            TxtSScheduleNo.ForeColor = Color.LightGray;
            TxtSScheduleNo.Text = "Press F1 For Choose";
            this.TxtSScheduleNo.Leave += new System.EventHandler(this.TxtSScheduleNo_Leave);
            this.TxtSScheduleNo.Enter += new System.EventHandler(this.TxtSScheduleNo_Enter);
        }


        private void TbCtrlTensch_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlTensch.SelectedTab.Text == "Edit")
                {
                    if (FlexEditSch.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        GrdTenSch.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
                        WaterMark();
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        GrdTenSch.Rows.Count = 2;
                        //BtnFirst.Visible = true;
                        //BtnLast.Visible = true;
                        //BtnPrevious.Visible = true;
                        //BtnNext.Visible = true;
                    }
                    else
                    {
                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        //BtnFirst.Visible = false;
                        //BtnLast.Visible = false;
                        //BtnPrevious.Visible = false;
                        //BtnNext.Visible = false;
                        DateTime Month = DateTime.Now;
                        CmbMonth.Text = Month.ToString("MMM");
                        DateTime Year = DateTime.Now;
                        SchYear.Text = Year.ToString("yyyy");
                    }
                }

                else
                {
                    TxtSchDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdTenSch.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdTenSch.Rows.Count = 2;
                        TxtSchDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtCustCode.Focus();
                        DateTime Month = DateTime.Now;
                        CmbMonth.Text = Month.ToString("MMM");
                        DateTime Year = DateTime.Now;
                        SchYear.Text = Year.ToString("yyyy");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectTenSch("FillGrid", "", MdlAuto.StrAccYear, "", "", "", "", "","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }


        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("MarketingCallsearch", "LocationMaster", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                case "Customer":
                    SW.SWComSearch("MarketingCallsearch", "CUSTOMERTEN", "Customer", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                    break;
                case "Part":
                    SW.SWComSearch("MarketingCallsearch", "PARTTEN", "Part", TxtCustCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Filter1":
                    SW.SWComSearch("MarketingCallsearch", "TENFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSPartNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                    break;
                case "Filter2":
                    SW.SWComSearch("MarketingCallsearch", "TENFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSScheduleNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                    break;
                case "CustPart":
                    SW.SWComSearch("MarketingCallsearch", "TENCUSTITEM", "CustPart", TxtCustCode.Text, "", "", "", "", "", "", "", "");
                    break;
            }

        }
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Filter1":
                        TxtSScheduleNo.Text = FrmViewNew.listvar;
                        break;

                    case "Filter2":
                        TxtSPartNo.Text = FrmViewNew.listvar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Customer":

                        TxtCustCode.Text = FrmViewNew.listvar;
                        TxtCustName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Part":
                        int RowCount = GrdTenSch.Rows.Count;
                        if (SW.SWFlexGridCheckReapted(GrdTenSch, FrmViewNew.listvar, 1))
                        {
                            RowCount = GrdTenSch.Rows.Count;
                            GrdTenSch[RowCount - 1, 1] = FrmViewNew.listvar;
                            GrdTenSch[RowCount - 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                            GrdTenSch[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            GrdTenSch[RowCount - 1, 5] = FrmViewNew.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("This Part No is Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(GrdTenSch);
                        GrdTenSch.Col = 3;
                        break;

                    case "CustPart":
                        TxtSelItem.Text = FrmViewNew.listvar;
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp1.Visible = true;
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp1.Visible = false;
            }
        }

        private void GrdTenSch_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (GrdTenSch.ColSel == 1)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTenSch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (GrdTenSch.ColSel == 1)
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                            FrmV.Show(this);                            
                        }
                    }                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTenSch_KeyDown(object sender, KeyEventArgs e)
            {
            try
           {   
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;

                }
                else if ((int)e.KeyCode == keyCode)
                {
                    if (GrdTenSch.ColSel == 1)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                        FrmV.Show(this);                        
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.C1RowDelete(GrdTenSch);
                    SW.SWRowHeaderNocomp(GrdTenSch);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(GrdTenSch);
                    SW.SWRowHeaderNocomp(GrdTenSch);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GrdTenSch, GrdTenSch.Cols.Count, 13);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTenSch_Enter(object sender, EventArgs e)
        {

        }

        private void GrdTenSch_Leave(object sender, EventArgs e)
        {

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
                String TentativeSchCust = SW.SWGet_Name("TentativeSchCust", "Tbl_SalesSettingScreen", "1", "1");
                if (TentativeSchCust == "Yes")
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(GrdTenSch))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                        if (SW.SWFlxGridValidate(GrdTenSch))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                  //  }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {

            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexEditSch.Rows.Count > 1)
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
            if (Convert.ToDouble(FlexEditSch.Rows.Count) > 2)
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

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShow.Focus();
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
            {
                if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                {
                    CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                    FillGrid("FillGrid1");
                }
            }
            else
            {
                MessageBox.Show("PageNumber Should Not be Empty");
            }
        }

        private void TxtSPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                }
            }

            else
            {
                e.Handled = true;
            } 
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdTenSch.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                }
            }     
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
            FrmV.ShowDialog(this);  
        }

        private void TxtSPartNo_Leave(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text.Length == 0)
            {
                TxtSPartNo.Text = "Press F1 For Choose";
                TxtSPartNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSPartNo_Enter(object sender, EventArgs e)
        {
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
                TxtSPartNo.ForeColor = Color.Black;
            }
        }

        private void TxtSScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdTenSch.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                }
            }     
        }

        private void TxtSScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                }
            }

            else
            {
                e.Handled = true;
            } 
        }

        private void TxtSScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
            FrmV.ShowDialog(this);  
        }

        private void TxtSScheduleNo_Leave(object sender, EventArgs e)
        {
            if (TxtSScheduleNo.Text.Length == 0)
            {
                TxtSScheduleNo.Text = "Press F1 For Choose";
                TxtSScheduleNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSScheduleNo_Enter(object sender, EventArgs e)
        {
            if (TxtSScheduleNo.Text == "Press F1 For Choose")
            {
                TxtSScheduleNo.Text = "";
                TxtSScheduleNo.ForeColor = Color.Black;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emp();
            FillGrid("Get");
            WaterMark();
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (TxtFrom.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                    {
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtFrom_LocationChanged(object sender, EventArgs e)
        {

        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalid Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            WaterMark();
        }

        private void FlexEditSch_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlexEditSch.Row;
            if (FlexEditSch.MouseRow > 0)
            {
                if (FlexEditSch.ColSel == 5)
                {
                    SW.SetFunctionalrights("Marketing", "Tentative Schedule");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";        
                    DisplayHeaderTable(Convert.ToString(FlexEditSch[CurrentRow, 1]));
                    DisplayDtTable(Convert.ToString(FlexEditSch[CurrentRow, 1]));
                    TbCtrlTensch.SelectedTab = tabPage1;
                    TxtLocationCode.Focus();

                }
                else if (FlexEditSch.ColSel == 6)
                {
                    SW.SetFunctionalrights("Marketing", "Tentative Schedule");
                    if (MdlAuto.StrDelete == "0")
                    {
                        MessageBox.Show("Delete not allow", CompanyName);
                        return;
                    }
                    string SchNo = Convert.ToString(FlexEditSch[CurrentRow, 1]);
                    string TblSchNo = SW.SWGet_Name("TenScheduleNo", "Tbl_TentativeSchHd", "TenScheduleNo", SchNo);
                    if (SchNo == TblSchNo)
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            FrmTentativeSch_Activated("", e);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectTenSch("Delete", Convert.ToString(FlexEditSch[CurrentRow, 1]), MdlAuto.StrAccYear, "", "", "", "", "", "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid("FillGrid1");
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                this.CurrentPageIndex = 1;
                                TxtPageNo.Text = CurrentPageIndex.ToString();
                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                CmbPageSize.SelectedIndex = 1;
                                CmbPageSize.SelectedIndex = 0;
                                FillGrid("FillGrid1");
                                if (FlexEditSch.Rows.Count > 1)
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
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                        }
                    }
                    else
                    {
                        MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        FillGrid("FillGrid1");
                        StrAction = "Save";
                        SW.SWFormButtonStatus(this, "Save");
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        CmbPageSize.SelectedIndex = 1;
                        CmbPageSize.SelectedIndex = 0;
                        FillGrid("FillGrid1");
                        if (FlexEditSch.Rows.Count > 1)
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
                }
            }
        }

        public void DisplayHeaderTable(String TenScheduleNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectTenSch("SelectHd", TenScheduleNo, MdlAuto.StrAccYear, "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtIncMat.Text = dt.Rows[0]["IncNo"].ToString();
                    TxtScheduleNo.Text = dt.Rows[0]["TenScheduleNo"].ToString();
                    TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EntryDatetime"]) == "")
                    {
                        TxtSchDate.Text = "";
                    }
                    else
                    {
                        TxtSchDate.Text = Convert.ToDateTime(dt.Rows[0]["EntryDatetime"]).ToString("dd/MM/yyyy");
                    }
                    CmbMonth.Text = dt.Rows[0]["ScheduleMonth"].ToString();
                    TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                    SchYear.Text = dt.Rows[0]["ScheduleYear"].ToString();
                    TxtLocationCode.Text = dt.Rows[0]["LocCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode",TxtLocationCode.Text);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String TenScheduleNo)
        {
            try
            {
                DataTable dt = new DataTable();
                GrdTenSch.Rows.Count = 1;
               dt = BL.SelectTenSch("SelectDt",TenScheduleNo, MdlAuto.StrAccYear, "", "", "", "", "","");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdTenSch.Rows.Add();
                        GrdTenSch[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                        GrdTenSch[i + 1, 2] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                        GrdTenSch[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                        GrdTenSch[i + 1, 4] = dt.Rows[i]["ScheduleQty"].ToString();
                        GrdTenSch[i + 1, 5] = dt.Rows[i]["Uom"].ToString();

                    }
                }
                SW.SWRowHeaderNocomp(GrdTenSch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTentativeSch_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void SchYear_Validated(object sender, EventArgs e)
        {
            //SW.NumberFormat(SchYear);
        }

        private void SchYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(SchYear, e);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void GrdTenSch_SetupEditor(object sender, RowColEventArgs e)
        {
            GrdTenSch.Cols[4].Editor = this.textBox1;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            TxtCustCode.Focus();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                GrdTenSch.Rows.Count = 1;
                GrdTenSch.Rows.Count = 1;
                SW.SetFunctionalrights("Marketing", "Tentative Schedule");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                GrdTenSch.Rows.Count = 2;
                BtnSubmit.Enabled = true;
                TxtSchDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtLocationCode.Focus();
                DateTime Month = DateTime.Now;
                CmbMonth.Text = Month.ToString("MMM");
                DateTime Year = DateTime.Now;
                SchYear.Text = Year.ToString("yyyy");
            }
        }

        private void GrdTenSch_Click(object sender, EventArgs e)
        {

        }

        private void FrmTentativeSch_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Tentative Schedule");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexEditSch_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexEditSch);
            FlexEditSch.Select(1, 1);
        }

        private void TxtSelItem_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("CustPart");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtSelItem_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustPart");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtSelItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustPart");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TENSCH");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtSelItem_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String ItemNo;
                int count = 0;
                for (int i = 0; i < GrdCustItem.Rows.Count - 1; i++)
                {
                    ItemNo = Convert.ToString(GrdCustItem[i + 1, 1]);
                    if ((ItemNo).ToUpper() == (TxtSelItem.Text).ToUpper())
                    {
                        GrdCustItem.Select(i + 1, 1);
                        count = count + 1;
                        CellStyle cs = GrdCustItem.Styles.Add("First");
                        cs.BackColor = Color.LightGreen;
                        GrdCustItem[i + 1, 6] = true;
                        GrdCustItem.SetCellStyle(i + 1, 1, cs);
                        GrdCustItem.SetCellStyle(i + 1, 3, cs);
                        GrdCustItem.SetCellStyle(i + 1, 4, cs);
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSelItem_Leave(object sender, EventArgs e)
        {
            try
            {
                String ItemNo;
                int count = 0;
                for (int i = 0; i < GrdCustItem.Rows.Count - 1; i++)
                {
                    ItemNo = Convert.ToString(GrdCustItem[i + 1, 1]);
                    if ((ItemNo).ToUpper() == (TxtSelItem.Text).ToUpper())
                    {
                        GrdCustItem.Select(i + 1, 1);
                        count = count + 1;
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSelAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSelAll.Checked == true)
                {
                    int i = 0;
                    int grdcount = GrdCustItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        GrdCustItem[i + 1, 5] = true;
                        i++;
                    }
                }
                else
                {
                    int i = 0;
                    int grdcount = GrdCustItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        GrdCustItem[i + 1, 5] = false;
                        i++;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                InnerPnl.Visible = false;
                InnerPnl.SendToBack();
                GrpItemSelect.Visible = false;
                GrpItemSelect.SendToBack();
                GrdCustItem.Visible = false;
                GrdCustItem.SendToBack();
                TxtSelItem.Clear();
                GrdTenSch.Rows.Count = 1;
                DataTable dt = new DataTable();
                DataTable DtItem = new DataTable();
                DataRow DRow = null;
                dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
                dt.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
                dt.Columns.Add(new DataColumn("UOM", typeof(string)));
                for (int i = 1; i < GrdCustItem.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GrdCustItem[i, 5]) == true)
                    {
                        if (Convert.ToString(GrdCustItem[i, 1]) != "")
                        {
                            DRow = dt.NewRow();
                            DRow["ItemCode"] = Convert.ToString(GrdCustItem[i, 1]);
                            DRow["ItemName"] = Convert.ToString(GrdCustItem[i, 2]);
                            DRow["CustomerPartNo"] = Convert.ToString(GrdCustItem[i, 3]);
                            DRow["UOM"] = Convert.ToString(GrdCustItem[i, 4]);
                            dt.Rows.Add(DRow);
                            DtItem = dt;
                        }
                    }
                }

                if (DtItem.Rows.Count > 0)
                {
                    for (int i = 0; i < DtItem.Rows.Count; i++)
                    {
                        GrdTenSch.Rows.Add();
                        GrdTenSch[i + 1, 1] = DtItem.Rows[i]["ItemCode"].ToString();
                        GrdTenSch[i + 1, 2] = DtItem.Rows[i]["CustomerPartNo"].ToString();
                        GrdTenSch[i + 1, 3] = DtItem.Rows[i]["ItemName"].ToString();
                        GrdTenSch[i + 1, 5] = DtItem.Rows[i]["UOM"].ToString();
                    }
                }
                else
                {
                    GrdTenSch.Rows.Count = 2;
                }
                SW.SWRowHeaderNocomp(GrdTenSch);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnItemSel_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtCustCode.Text == "")
                {
                    MessageBox.Show("Kindly please select the CustomerCode !", SW.strCompanyName);
                    TxtCustCode.Focus();
                    return;
                }

                InnerPnl.Visible = true;
                InnerPnl.BringToFront();
                GrpItemSelect.Visible = true;
                GrpItemSelect.BringToFront();
                GrdCustItem.Visible = true;
                GrdCustItem.BringToFront();
                GrdCustItem.Rows.Count = 1;
                GrdCustItem.Rows.Count = 2;
                TxtSelItem.Clear();

                DataTable Idt = new DataTable();
                Idt = BL.SelectTenSch("SelectItem", TxtCustCode.Text, MdlAuto.StrAccYear, "", "", "", "", "", "");

                if (Idt.Rows.Count > 0)
                {
                    for (int i = 0; i < Idt.Rows.Count; i++)
                    {
                        GrdCustItem.Rows.Add();
                        GrdCustItem[i + 1, 1] = Idt.Rows[i]["ItemCode"].ToString();
                        GrdCustItem[i + 1, 2] = Idt.Rows[i]["ItemName"].ToString();
                        GrdCustItem[i + 1, 3] = Idt.Rows[i]["CustomerPartNo"].ToString();
                        GrdCustItem[i + 1, 4] = Idt.Rows[i]["UOM"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(GrdCustItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }   
        }

    }

