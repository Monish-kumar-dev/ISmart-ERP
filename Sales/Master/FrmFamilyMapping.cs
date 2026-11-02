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
using C1.C1Excel;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class FrmFamilyMapping : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private static string CustCode = "";
        int _intIncNo;

        private string CustomerCode = "";
        public FrmFamilyMapping()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtCustCode.Focus();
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
             
                case "Edititem":
                    SW.SWComSearch("FamilyMapp", "Edititem", "Edititem", "", "", "", "", "", "", "", "", "");
                    break;
                case "SubItem":
                    SW.SWComSearch("FamilyMapp", "SubItem", "SubItem", TxtCustCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Item":
                    SW.SWComSearch("FamilyMapp", "ITEMMASTER", "Item", "", "", "", "", "", "", "", "", "");
                    break;                
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
              

                case "Item":
                    TxtCustCode.Text = FrmViewNew.listvar;
                    TxtCustName.Text = FrmViewNew.ListSubVar1;
                    break;

                case "Edititem":
                    TxtSCustCode.Text = FrmViewNew.listvar;
                    break;

                case "SubItem":

                    int RowCount = FlxGrdCustItemMap.Rows.Count;
                      if ((FlxGrdCustItemMap.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                        {
                            RowCount = FlxGrdCustItemMap.Rows.Count;
                            FlxGrdCustItemMap[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlxGrdCustItemMap[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            FlxGrdCustItemMap[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
       
                        
                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    else
                    {
                        int selectedRow = FlxGrdCustItemMap.Row;
                        if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                        {

                            FlxGrdCustItemMap[selectedRow, 1] = FrmViewNew.listvar;
                            FlxGrdCustItemMap[selectedRow, 2] = FrmViewNew.ListSubVar;
                            FlxGrdCustItemMap[selectedRow, 3] = FrmViewNew.ListSubVar1; 
                    
                          
                        }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    }
                    // int CurRow = FlxGrdCustItemMap.RowSel;
                    //if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                    //{
                    //    FlxGrdCustItemMap[CurRow, 1] = FrmViewNew.listvar;
                    //    FlxGrdCustItemMap[CurRow, 2] = FrmViewNew.ListSubVar;
                    //    FlxGrdCustItemMap[CurRow, 3] = FrmViewNew.ListSubVar1;                        
                    //}
                    //else
                    //{
                    //    MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                    //}
                    //SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    break;
            }
        }


        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_FamilyMap", "Inc_No", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, ""); 
               // _intIncNo = SW.SWGetMaxCode("Tbl_DisAssemblyEntryHd", "Inc_No", , "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = "DIE" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtEntryDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                }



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
                dt = BL.SelectFamilyMap("", "Show", "", "","");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectFamilyMap("", "Fill", CurrentPageIndex.ToString(), CmbPageSize.Text,"");
            }
            else if (Event == "SelectCheckCode")
            {
                dt = BL.SelectFamilyMap("", "Main", "", "","");
            }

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
                    SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                    SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["MainItemCode"].ToString();
                }
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectFamilyMap("", "Show", "", "","");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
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
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    Save();
                }
                else
                {
                    StrAction = "Update";
                    Save();
                }
        }
        public void Save()
        {           
               if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlxGrdCustItemMap))
                    {
                        if (StrAction == "Save")
                        {
                            if (SW.ServiceChkRepeatData("Tbl_FamilyMap", "MainItemCode", TxtCustCode.Text, "") == false)
                            {
                                TxtCustCode.Text = "";
                                TxtCustName.Text = "";
                                FlxGrdCustItemMap.Rows.Count = 1;
                                FlxGrdCustItemMap.Rows.Count = 2;
                                TxtCustCode.Focus();
                                return;

                            }
                        }
                        if (BtnSubmit.Text != "&Submit")
                        {
                            //if (SW.ChkReverseData("This Code", "Tbl_MachMainScheduleHd", "ItemCode", TxtCustCode.Text, "", "", "Maintenance Schedule") == false)
                            //{
                            //    return;
                            //}
                            //else
                            //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                            // }

                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                }
            }
        }
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertCustItemMap(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertCustItemMap(StrFlagtype);
            }
        }

        private void InsertCustItemMap(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProductName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("MainItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MainItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Inc_No", typeof(String)));
            DtData.Columns.Add(new DataColumn("AccYear", typeof(String)));

           // String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(TxtEntryNo.Text + '/' + TxtAccYear.Text);
                DRow["ProductCode"] = Convert.ToString(FlxGrdCustItemMap[i, "ItemCode"]);
                DRow["ProductName"] = Convert.ToString(FlxGrdCustItemMap[i, "ItemName"]);
                DRow["CustomerPartNo"] = Convert.ToString(FlxGrdCustItemMap[i, "CustomerPartNo"]);
                DRow["Qty"] = Convert.ToString(FlxGrdCustItemMap[i, "Qty"]);  
                DRow["SINO"] = Convert.ToInt32(i);
                DRow["MainItemCode"] = TxtCustCode.Text;
                DRow["MainItemName"] = TxtCustName.Text;
                DRow["EntryDate"] = TxtEntryDate.Text;
                DRow["Inc_No"] = _intIncNo;
                DRow["AccYear"] = TxtAccYear.Text;
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt.Rows.Clear();

            dt = BL.InsertFamilyMap(Convert.ToString(TxtEntryNo.Text + '/' + TxtAccYear.Text), Type, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString());

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Family Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Show");
                FillGrid("Fill");
                TxtCustCode.Focus();
                CodeGen();
                //if (SFlxGrdMacChkMap.Rows.Count > 1)
                //{
                //    FillGrid("Show");
                //    CmbPageSize.SelectedIndex = 0;
                //    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //    TxtPageNo.Text = "1";
                //    TxtPageNo.ReadOnly = false;
                //    FillGrid("Fill");
                //    TxtCustCode.Focus();
                //}
                //else
                //{
                //    FillGrid("Show");
                //    CmbPageSize.SelectedIndex = 0;
                //    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //    TxtPageNo.Text = "1";
                //    TxtPageNo.ReadOnly = true;
                //    BtnFirst.Visible = false;
                //    BtnLast.Visible = false;
                //    BtnPrevious.Visible = false;
                //    BtnNext.Visible = false;
                //    TxtPageNo.Text = "1";
                //    TxtPageNo.ReadOnly = true;
                //    FillGrid("Fill");
                //    TxtCustCode.Focus();
                //}
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Marketing", "Family Mapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid("Show");
                TxtCustCode.Focus();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSCustCode.Clear();
            FillGrid("Show");
            //FillGrid("Fill");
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
            //FillGrid("Show");
            FillGrid("Fill");
            TxtPageNo_Validated("", e);
        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {           
            if (TxtSCustCode.Text != "Press F1 For Choose")
            {
                FillGrid("Textchanged");  
            }
        }

        private void TxtSSubGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text.Length == 0)
            {
                TxtSCustCode.Text = "Press F1 For Choose";
                TxtSCustCode.ForeColor = Color.LightGray;
            }   
        }
        private void WaterMark()
        {
            //TxtSMacCode.ForeColor = Color.LightGray;
            //TxtSMacCode.Text = "Press F1 For Choose";
        }

        public void DisplayHeaderTable(String EntryNo, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectFamilyMap(EntryNo, "SelectHd", "", "", "");
            if (dt.Rows.Count > 0)
            {

                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                if (Convert.ToString(dt.Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = (Convert.ToDateTime(dt.Rows[0]["EntryDate"].ToString()).ToString("dd/MM/yyyy"));
                }
                TxtCustCode.Text = dt.Rows[0]["MainItemCode"].ToString();
                TxtCustName.Text = dt.Rows[0]["MainItemName"].ToString();               
            }
        }

        public void DisplayDt(String EntryNo, String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectFamilyMap(EntryNo, "SelectDt", "", "", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, "ItemCode"] = DT.Rows[i]["ProductCode"].ToString();
                    FlxGrdCustItemMap[i + 1, "CustomerPartNo"] = DT.Rows[i]["CustomerPartNo"].ToString();
                    FlxGrdCustItemMap[i + 1, "ItemName"] = DT.Rows[i]["ProductName"].ToString();
                    FlxGrdCustItemMap[i + 1, "Qty"] = DT.Rows[i]["Qty"].ToString();
                   
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void TxtCheckCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TxtCustCode.ReadOnly = false;
            }
            else
            {
                TxtCustCode.ReadOnly = true;
            }
        }

        
        private void BtnGet_Click(object sender, EventArgs e)
        { 
            if (TxtSCustCode.Text != "")
            {
             
                //SFlxGrdMacChkMap.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectFamilyMap(TxtSCustCode.Text, "Get", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        SFlxGrdMacChkMap.Rows.Add();
                        SFlxGrdMacChkMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["EntryNo"].ToString();
                        SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["MainItemCode"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
            
        }

        private void TxtMacNo_Validated(object sender, EventArgs e)
        {
            if (TxtCustCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ServiceChkRepeatData("Tbl_FamilyMap", "MainItemCode", TxtCustCode.Text, "") == false)
                    {
                        TxtCustCode.Text = "";
                        TxtCustCode.Focus();
                    }
                }
            }
        }

        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMacChkMap.MouseRow > 0)
            {
                   int selectedRow = SFlxGrdMacChkMap.Row;

                    if (SFlxGrdMacChkMap.ColSel == 3)
                    {
                         SW.SetFunctionalrights("Marketing", "Family Mapping");
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, "Update");
                        TxtEntryNo.ReadOnly = true;

                        string sp = (Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        CustomerCode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]);
                        string[] no = sp.Split('/');
                        TxtEntryNo.Text = no[0].Substring(no[0].Length - 8, 8);
                        DisplayHeaderTable(CustomerCode, "SelectHd");
                        DisplayDt(CustomerCode,"SelectDt");
                        TbCtrlMacChkMap.SelectedTab = Add;
                        SFlxGrdMacChkMap.Col = 1;
                        FlxGrdCustItemMap.Col = 2;
                        CodeGen();
                    }

                    else if (SFlxGrdMacChkMap.ColSel == 4)
                    {

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        SFlxGrdMacChkMap.Col = 1;
                   
                                    SW.SetFunctionalrights("Marketing", "Family Mapping");
                                //SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                //DisplayHeaderTable(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectHd");
                                //DisplayDt(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectDt");

                                DeleteDtData = BL.SelectFamilyMap(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "Delete", "", "","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    FlxGrdCustItemMap.Rows.Count = 1;
                                    FlxGrdCustItemMap.Rows.Count = 2;
                                    SW.SWCntrlsClear(this);
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");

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
                                        FlxGrdCustItemMap.Col = 2;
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
                                        FlxGrdCustItemMap.Col = 2;
                                    }
                                }

                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        
                    
            }
        }

        private void TbCtrlMacChkMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlMacChkMap.SelectedTab.Text == "Edit")
            {
                FillGrid("Fill");
                if (Convert.ToDouble(FlxGrdCustItemMap.Rows.Count) > 1)
                {
                    TxtSCustCode.Clear();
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
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    TxtPageNo.ReadOnly = true;
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid("Fill");
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    CodeGen();
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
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

        private void CmbMainType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMainType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                FrmV.ShowDialog(this);
                CodeGen();
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblhelp2.Visible = true;
            }
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                lblhelp2.Visible = false;
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
           
            if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                    FrmV.ShowDialog(this);
                    CodeGen();
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }            
            
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                FrmV.ShowDialog(this);
                CodeGen();

            }
                     
        }

        private void FlxGrdCustItemMap_Click(object sender, EventArgs e)
        {
            lblhelp3.Visible = true;
            LblRowInsert.Visible = true;
            lblrow.Visible = false;    
        }

        private void FlxGrdCustItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlxGrdCustItemMap.Row;
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SubItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                    FrmV.Show(this);
                }
            }
          
        }

        private void FlxGrdCustItemMap_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlxGrdCustItemMap.MouseRow != 0 && FlxGrdCustItemMap.MouseCol != 0)
            {
                if (TxtCustCode.Text != "")
                {
                    if (FlxGrdCustItemMap.ColSel == 1)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                        FrmV.ShowDialog(this);
                    }
                    if (FlxGrdCustItemMap.ColSel == 3)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                        FrmV.ShowDialog(this);
                    }
                }
            }
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            else if ((int)e.KeyCode == keyCode)
            {
                if (FlxGrdCustItemMap.ColSel == 1)
                {
                    Callsearch("SubItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                    FrmV.ShowDialog(this);
                }
             
            }
            else
            {
                e.SuppressKeyPress = false;
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Edititem");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Edititem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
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

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Edititem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void digit()
        {            
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxGrdCustItemMap[i, 6]) == "")
                {
                    FlxGrdCustItemMap[i, 6] = "0.000";
                }
               
            }
        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlxGrdCustItemMap[i + 1, 6]) == "")
                {
                    FlxGrdCustItemMap[i + 1, 6] = "0.000";
                }                
            }
        }

        private void FlxGrdCustItemMap_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            digit();
            Stringcheck();
        }

        private void FlxGrdCustItemMap_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlxGrdCustItemMap.Cols[6].Editor = this.textBox1;
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void FrmCustItemMap_Load(object sender, EventArgs e)
        {
                SW.SetFunctionalrights("Marketing", "Family Mapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdCustItemMap.Rows.Count = 2;
            SW.SWFormColor(this);
            //FillGrid("Show");
            //FillGrid("Fill");
            CmbPageSize.SelectedIndex = 0;
            FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            TxtPageNo.Text = "1";

            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
              //  FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
               // FillGrid("Fill");
                FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            }
            else
            {
                //FillGrid("Show");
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
              //  FillGrid("Fill");
                FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            }
            new FormBorderizer(this.Controls);
            TxtCustCode.Focus();
            WaterMark();
        }

        private void FrmCustItemMap_FormClosing(object sender, FormClosingEventArgs e)
        {
                SW.SetFunctionalrights("Marketing", "Family Mapping");
            e.Cancel = true;
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmCustItemMap_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void SFlxGrdMacChkMap_Click(object sender, EventArgs e)
        {

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SFlxGrdMacChkMap.Cols[8].Visible = false;
            SFlxGrdMacChkMap.Cols[9].Visible = false;

            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                SFlxGrdMacChkMap.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
            SFlxGrdMacChkMap.Cols[8].Visible = true;
            SFlxGrdMacChkMap.Cols[9].Visible = true;
        }

        private void FlxGrdCustItemMap_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                Callsearch("SubItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FamilyMapping");
                FrmV.ShowDialog(this);
            }
        }  
    }
}
