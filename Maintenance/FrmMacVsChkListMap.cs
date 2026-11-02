using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Reflection;
using System.Resources;

namespace SWOT_MFG
{
    public partial class FrmMacVsChkListMap : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private string MaintenCategory,SItemCode = "";
        int _intIncNo,SDummy;

        public FrmMacVsChkListMap()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtMacNo.Focus();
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
        
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "MainType":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MAINTYPEMASTER", "MainType", "", "", "", "", "", "", "", "", "");
                    break;
                case "MacChkMap":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MACCHKLISTMAPMASTER", "MacChkMap", "", "", "", "", "", "", "", "", "");
                    break;
                case "MacChk":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "MACCHKLISTMASTER", "MacChk", "", "", "", "", "", "", "", "", "");
                    break;
                case "Item":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "ITEMSELECT", "Item", MaintenCategory, CmbMacChkMap.Text, CmbMainType.Text, "", "", "", "", "", "");
                    break;
                case "RepeatItemCode":
                    SW.SWComSearch("MaintenanceMasterCallsearch", "ITEMSELECT1", "RepeatItemCode", MaintenCategory, CmbMacChkMap.Text, CmbMainType.Text, "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "MacChkMap":
                    SItemCode = FrmViewNew.listvar;
                    SDummy =Convert.ToInt16(FrmViewNew.ListSubVar3);
                    TxtSMacCode.Text = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", SItemCode);
                    break;

                case "Item":
                    TxtMacNo.Text = FrmViewNew.listvar;
                    TxtMacName.Text = FrmViewNew.ListSubVar;
                    FlxGrdMacChkMap.Focus();
                    break;
                
                case "MainType":
                    MaintenCategory = FrmViewNew.listvar;
                    TxtMainType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MaintenCategory);                    
                    CmbMainType.Focus();
                    break;

                case "MacChk":
                    int CurRow = FlxGrdMacChkMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlxGrdMacChkMap, FrmViewNew.listvar, 1))
                    {
                        FlxGrdMacChkMap[CurRow, 1] = FrmViewNew.listvar;
                        FlxGrdMacChkMap[CurRow, 2] = FrmViewNew.ListSubVar;
                        FlxGrdMacChkMap[CurRow, 3] = FrmViewNew.ListSubVar1;
                        FlxGrdMacChkMap[CurRow, 4] = FrmViewNew.ListSubVar2;
                        FlxGrdMacChkMap[CurRow, 5] = FrmViewNew.ListSubVar3;
                        TimeSpan t1 = TimeSpan.Parse("00:00");
                        for (int i = 1; i < FlxGrdMacChkMap.Rows.Count; i++)
                        {
                            TimeSpan t2 = TimeSpan.Parse(FlxGrdMacChkMap[i, 5].ToString() + ":00");
                            t1 = t1.Add(t2);
                            txttotaltime.Text = t1.ToString();
                        }
                    }
                    else
                    {
                        MessageBox.Show("This CheckList Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlxGrdMacChkMap);
                    break;

                case "RepeatItemCode":
                    TxtReItemcode.Text = FrmViewNew.listvar;
                    TxtReItemName.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }

        private void FillGrid( string Event)
        {

            con = SW.SwotConnection();
            con.Open();
            SFlxGrdMacChkMap.Rows.Count = 1;
            DataTable dt = new DataTable();
            
            if (Event == "Show")
            {
                dt = BL.SelectMacVsChkMap("Show","","","");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectMacVsChkMap("Fill", CurrentPageIndex.ToString(), CmbPageSize.Text,"");
            }
            //else if (Event == "SelectCheckCode")
            //{
            //    dt = BL.SelectMacVsChkMap("",TxtMacNo.Text,"", "Main", "", "","");
            //}

            FillData(dt);            
        }
        private void FillData(DataTable dt)
        {
            SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    SFlxGrdMacChkMap.Rows.Add();
                    SFlxGrdMacChkMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    MaintenCategory = dt.Rows[i]["MainCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());                                      
                    SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                    SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    SFlxGrdMacChkMap[i + 1, 7] = dt.Rows[i]["DummyNo"].ToString();
                    //SFlxGrdMacChkMap[i + 1, 7] = dt.Rows[i]["SchType"].ToString();
                }
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectMacVsChkMap("Show", "", "","");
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("Fill");
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                    TxtPageNo.Text = "1";
                }
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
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
            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void txtPageSize_Validated(object sender, EventArgs e)
        {
            
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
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

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("Fill");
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

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("Fill");
            }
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
                        if (SW.ServiceChkRepeatDataFour("Tbl_MacChkHd", "ItemCode", TxtMacNo.Text, "MainCode", MaintenCategory, "MainType", CmbMainType.Text, "SchType", CmbMacChkMap.Text, "") == false)
                        {
                            TxtMacNo.Text = "";
                            TxtMacName.Text = "";
                            TxtMainType.Text = "";
                            CmbMacChkMap.SelectedIndex = -1;
                            FlxGrdMacChkMap.Rows.Count = 1;
                            FlxGrdMacChkMap.Rows.Count = 2;
                            TxtMacNo.Focus();
                            return;
                        }
                        if (SW.SWFlxGridValidate(FlxGrdMacChkMap))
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
                    StrAction = "Update";
                    //if (SW.ChkReverseDataFour("This Item Code", "Tbl_MachMainScheduleHd", "MainCode", MaintenCategory, "MainType", Convert.ToString(CmbMainType.Text), "ItemCode", Convert.ToString(TxtMacNo.Text), "SchType", Convert.ToString(CmbMacChkMap.Text), "Maintenance Schedule") == false)
                    //{
                    //    return;
                    //}
                    //else
                    //{
                        StrAction = "Update";
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWFlxGridValidate(FlxGrdMacChkMap))
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }
                        }
                    //}
                }

                //if (TxtMaintenanceType.Text == "")
                //{
                //    MessageBox.Show("Maintenance Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtMaintenanceType.Focus();
                //}
                //else if (TxtMachineCode.Text == "")
                //{
                //    MessageBox.Show("Machine Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtMachineCode.Focus();
                //}
                
            }
                //if (BtnSubmit.Text == "&Submit")
                //{
                //    StrAction = "Save";
                //    Save();
                //}
                //else
                //{
                //    StrAction = "Update";
                //    Save();
                //}
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }
        //public void Save()
        //{
        //    if (SW.ValidateForm(this))
        //    {
        //        if (SW.SWFlxGridValidate(FlxGrdMacChkMap))
        //        {
        //            if (StrAction == "Save")
        //            {
        //                if (SW.ServiceChkRepeatDataFour("Tbl_MacChkHd", "ItemCode", TxtMacNo.Text, "MainCode", MaintenCategory, "MainType", CmbMainType.Text, "SchType", CmbMacChkMap.Text, "") == false)
        //                {
        //                    TxtMacNo.Text = "";
        //                    TxtMacName.Text = "";
        //                    TxtMainType.Text = "";
        //                    CmbMacChkMap.SelectedIndex = -1;
        //                    FlxGrdMacChkMap.Rows.Count = 1;
        //                    FlxGrdMacChkMap.Rows.Count = 2;
        //                    TxtMacNo.Focus();
        //                    return;

        //                }
        //            }
        //            //if (BtnSubmit.Text != "&Submit")
        //            //{
        //            //    if (SW.ChkReverseDataFour("This Item Code", "Tbl_MachMainScheduleHd", "MainCode", MaintenCategory, "MainType", Convert.ToString(CmbMainType.Text), "ItemCode", Convert.ToString(TxtMacNo.Text), "SchType", Convert.ToString(CmbMacChkMap.Text), "Maintenance Schedule"))
        //            //    {                        
        //            //        return;
        //            //    }
        //            //    else
        //            //    {
        //            //        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
        //            //        {
        //            //            ChangeRecord(StrAction);
        //            //        }
        //            //    }

        //            //}
        //            else
        //            {
        //                if (SW.ChkReverseDataFour("This Item Code", "Tbl_MachMainScheduleHd", "MainCode", MaintenCategory, "MainType", Convert.ToString(CmbMainType.Text), "ItemCode", Convert.ToString(TxtMacNo.Text), "SchType", Convert.ToString(CmbMacChkMap.Text), "Maintenance Schedule"))
        //                {
        //                    return;
        //                }
        //                else
        //                {
        //                    StrAction = "Update";
        //                    if (SW.ValidateForm(this))
        //                    {
        //                        if (SW.SWFlxGridValidate(FlxGrdMacChkMap))
        //                        {
        //                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
        //                            {
        //                                ChangeRecord(StrAction);
        //                            }
        //                        }
        //                    }

        //                }
        //            }
        //        }

        //    }
        //}
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertMacChkList(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertMacChkList(StrFlagtype);
            }
        }
        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_MacChkHd", "IncNo", "", "", "", "");            
            Dummy.Text = Convert.ToString(string.Format("{0:D1}", _intIncNo));            
        }
        private void InsertMacChkList(String Type)
        {
            
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("DummyNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CheckCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            String EntryDate = SW.SWDateNow().ToString();
            if (StrAction == "Save")
            {
                CodeGen();
                if (SW.ChkRepeatDataFour("Tbl_MacChkHd", "ItemCode", TxtMacNo.Text, "MainCode", MaintenCategory, "MainType", CmbMainType.Text, "SchType", CmbMacChkMap.Text) == false)
                {
                    TxtMacNo.Text = "";
                    TxtMainType.Text = "";
                    CmbMainType.Text = "";
                    CmbMacChkMap.Text = "";
                    return;
                }
            }
            else if (StrAction == "Update")
            {
                _intIncNo = Convert.ToInt32(Dummy.Text);
            }
            for (int i = 1; i < FlxGrdMacChkMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["ItemCode"] = TxtMacNo.Text;
                DRow["CheckCode"] = Convert.ToString(FlxGrdMacChkMap[i, 1]);
                DRow["SINO"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt.Rows.Clear();

            dt = BL.InsertMachiChkMap(CmbMainType.Text,TxtMacNo.Text,CmbMacChkMap.Text,Type,DtAllocate, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(),MaintenCategory,Dummy.Text,Convert.ToString(_intIncNo));

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdMacChkMap.Rows.Count = 1;
                FlxGrdMacChkMap.Rows.Count = 2;                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Maintenance", "Check List Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Show");
                FillGrid("Fill");
                CmbMainType.SelectedIndex = 0;
                CmbMacChkMap.SelectedIndex = 0;
                TxtMainType.Focus();
                if (SFlxGrdMacChkMap.Rows.Count > 1)
                {
                    FillGrid("Show");
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    TxtPageNo.ReadOnly = false;
                    FillGrid("Fill");
                    FlxGrdMacChkMap.Rows.Count = 1;
                    FlxGrdMacChkMap.Rows.Count = 2;
                    CmbMainType.SelectedIndex = 0;
                    CmbMacChkMap.SelectedIndex = 0;
                    TxtMainType.Focus();

                }
                else
                {
                    FillGrid("Show");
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
                    FlxGrdMacChkMap.Rows.Count = 1;
                    FlxGrdMacChkMap.Rows.Count = 2;
                    CmbMainType.SelectedIndex = 0;
                    CmbMacChkMap.SelectedIndex = 0;
                    TxtMainType.Focus();
                }
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Check List Mapping");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdMacChkMap.Rows.Count = 1;
                FlxGrdMacChkMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid("Show");
                CmbMacChkMap.SelectedIndex = 0;
                CmbMainType.SelectedIndex = 0;
                TxtMainType.Focus();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSMacCode.Clear();
            FillGrid("Show");
            FillGrid("Fill");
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

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {
           
            if (TxtSMacCode.Text != "Press F1 For Choose")
            {
                FillGrid("Textchanged");
               
            }
        }

        private void TxtSSubGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtSMacCode.Text.Length == 0)
            {
                TxtSMacCode.Text = "Press F1 For Choose";
                TxtSMacCode.ForeColor = Color.LightGray;
            }   
        }
        private void WaterMark()
        {
            //TxtSMacCode.ForeColor = Color.LightGray;
            //TxtSMacCode.Text = "Press F1 For Choose";
        }

        public void DisplayHeaderTable(String Type, String DummyNo)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectMacVsChkMap("SelectHd", "", "", DummyNo);
            if (dt.Rows.Count > 0)
            {
                MaintenCategory = dt.Rows[0]["MainCode"].ToString();
                TxtMainType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode",MaintenCategory);
                TxtMacNo.Text = dt.Rows[0]["ItemCode"].ToString();
                CmbMainType.Text = dt.Rows[0]["MainType"].ToString();
                TxtMacName.Text = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[0]["ItemCode"].ToString());
                CmbMacChkMap.Text = dt.Rows[0]["SchType"].ToString();
                Dummy.Text = dt.Rows[0]["DummyNo"].ToString(); 
            }
        }
        public void DisplayDt(String Type, String DummyNo)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectMacVsChkMap("SelectDt", "", "", DummyNo);
           
            FlxGrdMacChkMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdMacChkMap.Rows.Add();
                    FlxGrdMacChkMap[i + 1, 1] = SW.SWGetTblFld("CheckCode", "Tbl_MacChkDt", "DummyNo", DummyNo, "CheckCode", DT.Rows[i]["CheckCode"].ToString(),"","");
                    FlxGrdMacChkMap[i + 1, 2] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                    FlxGrdMacChkMap[i + 1, 3] = SW.SWGet_Name("ModeofCheck", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                    FlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("Specification", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                    FlxGrdMacChkMap[i + 1, 5] = SW.SWGet_Name("TotalTime", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString()); 
                }
                SW.SWRowHeaderNocomp(FlxGrdMacChkMap);
            }
        }

        public void DisplayDtclone(String Type, String ItemCode)
        {


            DataTable dt1 = new DataTable();
            dt1 = BL.SelectMacVsChkMapNew("Dummy", MaintenCategory, CmbMainType.Text, CmbMacChkMap.Text, TxtReItemcode.Text);
            string d=dt1.Rows[0]["DummyNo"].ToString();
            DataTable DT = new DataTable();

            DT = BL.SelectMacVsChkMap(Type, "", "", d);
            FlxGrdMacChkMap.Rows.Count = 1;
             if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdMacChkMap.Rows.Add();
                    FlxGrdMacChkMap[i + 1, 1] = SW.SWGetTblFld("CheckCode", "Tbl_MacChkDt", "ItemCode", ItemCode, "CheckCode", DT.Rows[i]["CheckCode"].ToString(), "", "");
                    FlxGrdMacChkMap[i + 1, 2] = SW.SWGet_Name("CheckPoints", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                    FlxGrdMacChkMap[i + 1, 3] = SW.SWGet_Name("ModeofCheck", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                    FlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("Specification", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString());
                    FlxGrdMacChkMap[i + 1, 5] = SW.SWGet_Name("TotalTime", "Tbl_Checklist", "CheckCode", DT.Rows[i]["CheckCode"].ToString()); 
                }
                SW.SWRowHeaderNocomp(FlxGrdMacChkMap);
            }
        }

        private void TxtCheckCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TxtMacNo.ReadOnly = false;
            }
            else
            {
                TxtMacNo.ReadOnly = true;
            }
        }

        private void TxtCheckCode_Leave(object sender, EventArgs e)
        {
            if (TxtMacNo.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_Checklist", "CheckCode", TxtMacNo.Text) == false)
                    {
                        TxtMacNo.Text = "";

                        TxtMacNo.Focus();
                    }
                }
            }
        }

        private void TxtSCheckCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSCheckCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MacCheck");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkList");
            FrmV.ShowDialog(this);
        }

        private void TxtSCheckCode_Enter(object sender, EventArgs e)
        {
            if (TxtSMacCode.Text == "Press F1 For Choose")
            {
                TxtSMacCode.Text = "";
                TxtSMacCode.ForeColor = Color.Black;
            } 
        }

        private void TxtSCheckCode_Leave(object sender, EventArgs e)
        {
            if (TxtSMacCode.Text.Length == 0)
            {
                TxtSMacCode.Text = "Press F1 For Choose";
                TxtSMacCode.ForeColor = Color.LightGray;
            }  
        }

        private void TxtSCheckCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MacCheck");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkList");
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

        private void TxtSCheckCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MacCheck");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkList");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (SItemCode != "")
            {
                SFlxGrdMacChkMap.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectMacVsChkMap("SelectHd", "", "", SDummy.ToString());
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        SFlxGrdMacChkMap.Rows.Add();
                        MaintenCategory = dt.Rows[i]["MainCode"].ToString();                        
                        SFlxGrdMacChkMap[i + 1, 1] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[i]["MainCode"].ToString());
                        SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["MainType"].ToString();
                        SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                        SFlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        SFlxGrdMacChkMap[i + 1, 7] = dt.Rows[i]["DummyNo"].ToString();
                        //SFlxGrdMacChkMap[i + 1, 7] = dt.Rows[i]["SchType"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
            
        }

        private void TxtMacNo_Validated(object sender, EventArgs e)
        {
            if (TxtMacNo.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ServiceChkRepeatDataFour("Tbl_MacChkHd", "ItemCode", TxtMacNo.Text, "MainCode", MaintenCategory, "MainType", CmbMainType.Text, "SchType", CmbMacChkMap.Text, "") == false)
                    {                        
                        //MessageBox.Show("This Item Code'" + TxtMacNo.Text + "' is Already Processed",SW.strCompanyName);
                        TxtMacNo.Text = "";
                        TxtMacName.Text = "";
                        TxtMacNo.Focus();
                        return;
                    }
                }
            }
        }

        private void TxtMacNo_DoubleClick(object sender, EventArgs e)
        {
            if ((CmbMainType.Text != "")&&(TxtMainType.Text!=""))
            {
                if (StrAction == "Save")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.ShowDialog(this);                                        
                }
            }
            else if ((CmbMainType.Text != "") && (TxtMainType.Text == ""))
            {
                MessageBox.Show("Please Select Maintenance Category",SW.strCompanyName);
            }
            else if ((CmbMainType.Text == "") && (TxtMainType.Text != ""))
            {
                MessageBox.Show("Please Select Maintenance Type", SW.strCompanyName);
            }
            else
            {
                MessageBox.Show("Please Select  Maintenance Category and Maintenance Type", SW.strCompanyName);
            }
        }

        private void TxtMacNo_KeyDown(object sender, KeyEventArgs e)
        {
            if ((CmbMainType.Text != "") && (TxtMainType.Text != ""))
            {
                if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                        FrmV.ShowDialog(this); 
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            else if ((CmbMainType.Text != "") && (TxtMainType.Text == ""))
            {
                MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
            }
            else if ((CmbMainType.Text == "") && (TxtMainType.Text != ""))
            {
                MessageBox.Show("Please Select Maintenance Type", SW.strCompanyName);
            }
            else
            {
                MessageBox.Show("Please Select  Maintenance Category and Maintenance Type", SW.strCompanyName);
            }
        }

        private void TxtMacNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((CmbMainType.Text != "") && (TxtMainType.Text != ""))
            {
                if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.ShowDialog(this); 

                }
            }
            else if ((CmbMainType.Text != "") && (TxtMainType.Text == ""))
            {
                MessageBox.Show("Please Select Maintenance Category", SW.strCompanyName);
            }
            else if ((CmbMainType.Text == "") && (TxtMainType.Text != ""))
            {
                MessageBox.Show("Please Select Maintenance Type", SW.strCompanyName);
            }
            else
            {
                MessageBox.Show("Please Select  Maintenance Category and Maintenance Type", SW.strCompanyName);
            }
        }

        private void TxtMacNo_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                if (CmbMainType.SelectedIndex != 0)
                {
                    if (CmbMacChkMap.SelectedIndex != 0)
                    {
                        lblhelp.Visible = true;
                    }
                    else
                    {
                        MessageBox.Show("Please Select Valid Schedule Type", SW.strCompanyName);
                        CmbMacChkMap.Focus();
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Valid Maintenance Type",SW.strCompanyName);
                    CmbMainType.Focus();
                }
                
            } 
        }

        private void TxtMacNo_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblhelp.Visible = false;
            }  
        }

        private void GrdMacchkMap_Enter(object sender, EventArgs e)
        {
            if(CmbMacChkMap.SelectedIndex == 0)
            {
                MessageBox.Show("Schedule Should Not Be Empty",SW.strCompanyName);
                CmbMacChkMap.Focus();
                lblhelp3.Visible = true;
                LblRowInsert.Visible = true;
                lblrow.Visible = false;
            }
            
        }

        private void GrdMacchkMap_Leave(object sender, EventArgs e)
        {
            lblhelp3.Visible = false;
            lblrow.Visible = false;
            LblRowInsert.Visible = false;
        }

        private void GrdMacchkMap_Validated(object sender, EventArgs e)
        {

        }

        private void GrdMacchkMap_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            else if ((int)e.KeyCode == keyCode)
            {
                if (FlxGrdMacChkMap.ColSel == 1)
                {
                    Callsearch("MacChk");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.ShowDialog(this);
                }
            }
            else
            {
                e.SuppressKeyPress = false;
            }
            if (e.KeyCode == Keys.F2)
            {
                lblrow.Visible = true;
                SW.C1RowDelete(FlxGrdMacChkMap);
                SW.SWRowHeaderNocomp(FlxGrdMacChkMap);   
                TimeSpan t1 = TimeSpan.Parse("00:00");
                if (FlxGrdMacChkMap.Rows.Count > 0)
                {
                        for (int i = 1; i < FlxGrdMacChkMap.Rows.Count; i++)
                        {
                            TimeSpan t2 = TimeSpan.Parse(FlxGrdMacChkMap[i, 5].ToString() + ":00");
                            t1 = t1.Add(t2);
                            txttotaltime.Text = t1.ToString();
                        }
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdMacChkMap);
                SW.SWRowHeaderNocomp(FlxGrdMacChkMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdMacChkMap, FlxGrdMacChkMap.Cols.Count, 13);
            }
        }

        private void FrmMacVsChkListMap_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Check List Mapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdMacChkMap.Rows.Count = 2;
            SW.SWFormColor(this);
            //FillGrid("Show");
            //FillGrid("Fill");
            CmbMainType.SelectedIndex = 0;
            CmbMacChkMap.SelectedIndex = 0;
            CmbPageSize.SelectedIndex = 0;
            TxtMainType.Focus();
            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                //FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                //FillGrid("Fill");
                CmbMainType.SelectedIndex = 0;
                CmbMacChkMap.SelectedIndex = 0;
                TxtMainType.Focus();
            }
            else
            {
               // FillGrid("Show");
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
                //FillGrid("Fill");
                CmbMainType.SelectedIndex = 0;
                CmbMacChkMap.SelectedIndex = 0;
                TxtMainType.Focus();
            }
            new FormBorderizer(this.Controls);
            TxtMainType.Focus();
            WaterMark();
        }

        private void FrmMacVsChkListMap_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void FrmMacVsChkListMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Maintenance", "Check List Mapping");
            e.Cancel = true;
            SW.SetFunctionalrights("Maintenance", "Check List Mapping");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void TxtSMacCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("MacChkMap");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
            FrmV.ShowDialog(this);
        }

        private void TxtSMacCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MacChkMap");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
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

        private void TxtSMacCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MacChkMap");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TxtSMacCode_Enter(object sender, EventArgs e)
        {
            //LblSHelp2.Visible = true;
        }

        private void TxtSMacCode_Leave(object sender, EventArgs e)
        {
            //LblSHelp2.Visible = false;
        }

        private void TxtMainType_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtMainType_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblhelp.Visible = true;
            } 
        }

        private void TxtMainType_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblhelp.Visible = false;
            } 
        }

        private void TxtMainType_KeyDown(object sender, KeyEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainType");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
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
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("MainType");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FlxGrdMacChkMap_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (TxtMacNo.Text != "")
            {
                if (FlxGrdMacChkMap.ColSel == 1)
                {
                    Callsearch("MacChk");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.ShowDialog(this);
                }
            }                    
        }

        private void FlxGrdMacChkMap_Click(object sender, EventArgs e)
        {
            lblhelp3.Visible = true;
            LblRowInsert.Visible = true;
            lblrow.Visible = false;            
        }

        private void FlxGrdMacChkMap_DoubleClick(object sender, EventArgs e)
        {

        }

        private void FlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {

        }

        private void FlxGrdMacChkMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlxGrdMacChkMap.Row;
            if (FlxGrdMacChkMap.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("MacChk");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.Show(this);
                }
            }
        }

        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMacChkMap.MouseRow > 0)
            {
                   int selectedRow = SFlxGrdMacChkMap.Row;

                    if (SFlxGrdMacChkMap.ColSel == 5)
                    {
                        SW.SetFunctionalrights("Maintenance", "Check List Mapping");
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, "Update");                                            
                        TxtMainType.ReadOnly = true;
                        TxtMacNo.ReadOnly = true;
                        String MainCode = SW.SWGet_Name("MainCode", "Tbl_MacChkHd", "DummyNo", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]));
                        TxtMainType.Text = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", MainCode);                        
                        CmbMainType.Text = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]);
                        String ItemCode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 3]);
                        String DummyNo = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]);
                        if (!SW.ChkReverseDataFour("This Item Code", "Tbl_MachMainScheduleHd", "MainCode", MainCode, "MainType", Convert.ToString(CmbMainType.Text), "ItemCode", ItemCode, "DummyNo", DummyNo, "Maintenance Schedule"))
                        {
                            BtnSubmit.Enabled = false;
                        }
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update"; 
                        DisplayHeaderTable("SelectHd", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]));
                        DisplayDt("SelectDt", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]));
                        TbCtrlMacChkMap.SelectedTab = Add;
                        SFlxGrdMacChkMap.Col = 1;
                        FlxGrdMacChkMap.Col = 2;
                    }

                    else if (SFlxGrdMacChkMap.ColSel == 6)
                    {
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        SW.SetFunctionalrights("Maintenance", "Check List Mapping");
                        SFlxGrdMacChkMap.Col = 1;
                        if (SW.ChkReverseDataFour("This Maintenance Category Code", "Tbl_MachMainScheduleHd", "MainCode", MaintenCategory, "MainType", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "ItemCode", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 3]), "DummyNo", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]), "Maintenance Schedule"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                //String DItemcode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 3]);
                                //String DMainCode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]);
                                //String DMainType = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]);
                                String DDummyNo = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]);
                                //String DSchType = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]);
                                //string TempDummyNo = SW.SWGet_Name("DummyNo", "Tbl_MacChkHd", "DummyNo", DDummyNo);
                                //if (DDummyNo == TempDummyNo)
                                string TempDummyNo = SW.SWGet_Name("DummyNo", "Tbl_MacChkHd", "DummyNo", DDummyNo);
                                if (DDummyNo == TempDummyNo)
                                {
                                    //SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();

                                    DisplayHeaderTable("SelectHd", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]));
                                    DisplayDt("SelectDt",Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]));

                                    DeleteDtData = BL.SelectMacVsChkMap("Delete", "", "", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 7]));
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                        FlxGrdMacChkMap.Rows.Count = 1;
                                        FlxGrdMacChkMap.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        CmbMacChkMap.SelectedIndex = 0;
                                        if (SFlxGrdMacChkMap.Rows.Count > 1)
                                        {
                                            FillGrid("Show");
                                            CmbPageSize.SelectedIndex = 1;
                                            CmbPageSize.SelectedIndex = 0;
                                            this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = false;
                                            FillGrid("Fill");
                                            FlxGrdMacChkMap.Col = 2;
                                            CmbMacChkMap.SelectedIndex = 0;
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
                                            FlxGrdMacChkMap.Col = 2;
                                            CmbMacChkMap.SelectedIndex = 0;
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
                                    FlxGrdMacChkMap.Col = 2;                                    
                                }
                            }
                    }
                    }
                
            }
        }

        private void TbCtrlMacChkMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlMacChkMap.SelectedTab.Text == "Edit")
            {
                FillGrid("Fill");
                if (Convert.ToDouble(FlxGrdMacChkMap.Rows.Count) > 1)
                {
                    TxtSMacCode.Clear();
                    //FlxGrdMacChkMap.Rows.Count = 1;
                    //FlxGrdMacChkMap.Rows.Count = 2;
                    //SW.SWCntrlsClear(this);
                    TxtPageNo.ReadOnly = false;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    FillGrid("Fill");
                }
                else
                {
                    FlxGrdMacChkMap.Rows.Count = 1;
                    FlxGrdMacChkMap.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    TxtPageNo.ReadOnly = true;
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid("Fill");
                    FlxGrdMacChkMap.Rows.Count = 1;
                    FlxGrdMacChkMap.Rows.Count = 2;
                    CmbMainType.SelectedIndex = 0;
                    CmbMacChkMap.SelectedIndex = 0;
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    FlxGrdMacChkMap.Rows.Count = 1;
                    FlxGrdMacChkMap.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    CmbMainType.SelectedIndex = 0;
                    CmbMacChkMap.SelectedIndex = 0;
                }
            }  
        }

        private void TxtPageNo_Enter(object sender, EventArgs e)
        {
            if (SFlxGrdMacChkMap.Rows.Count > 1)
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

        private void CmbMainType_Enter(object sender, EventArgs e)
        {
            if (TxtMainType.Text == "")
            {
                MessageBox.Show("Please Select Maintenance Category",SW.strCompanyName);
            }
        }

        private void CmbMainType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMainType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMacChkMap_Validated(object sender, EventArgs e)
        {
            
        }

        private void BtnSubmit_Validated(object sender, EventArgs e)
        {
            if ((TxtMacNo.Text != "") && (TxtMainType.Text != ""))
            {
                if ((CmbMainType.Text != "") && (CmbMacChkMap.Text != ""))
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatDataThree("Tbl_MacChkHd", "ItemCode", TxtMacNo.Text, "MainCode", TxtMainType.Text, "MainType", CmbMainType.Text) == false)
                        {
                            TxtMacNo.Text = "";
                            TxtMainType.Text = "";
                            CmbMainType.Text = "";
                            CmbMacChkMap.Text = "";
                            return;
                        }
                    }
                }
            }
        }

        private void TxtReItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RepeatItemCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
               
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RepeatItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.Show(this);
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

        private void TxtReItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RepeatItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "MacChkListMap");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRepeat_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRepeat.Checked == true)
            {
                LblReitem.Visible = true;
                TxtReItemName.Visible = true;
                BtnProcess.Visible = true;
            }
            else
            {
                LblReitem.Visible = false;
                TxtReItemName.Visible = false;
                BtnProcess.Visible = false;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {

                DataTable Dt = new DataTable();
                DisplayDtclone("SelectcloneDt", TxtReItemcode.Text);
              
             }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }  
    }
}
