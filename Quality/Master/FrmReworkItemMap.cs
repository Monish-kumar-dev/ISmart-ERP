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
    public partial class FrmReworkItemMap : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private static string CustCode = "";

        private string ItemCode = "";
        public FrmReworkItemMap()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtItemCode.Focus();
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
                case "Item":
                    SW.SWComSearch("ReworkItemMap", "ITEMMASTER", "Item", "", "", "", "", "", "", "", "", "");
                    break;
                case "Op":
                    SW.SWComSearch("ReworkItemMap", "OPERATION", "Op", TxtItemCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "Rework":
                    SW.SWComSearch("ReworkItemMap", "REWORKITEMMASTER", "Rework", "", "", "", "", "", "", "", "", "");
                    break;               
            }
        }
        String Rework;
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Rework":
                    ItemCode = FrmViewNew.listvar;
                    Rework = FrmViewNew.ListSubVar;
                    TxtSItemCode.Text = FrmViewNew.listvar;
                    break;

                case "Item":
                    TxtItemCode.Text = FrmViewNew.listvar;
                    TxtReworkCode.Focus();
                    break;


                case "Op":
                     int CurRow = FlxGrdCustItemMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                    {
                        FlxGrdCustItemMap[CurRow, 1] = FrmViewNew.listvar;
                        FlxGrdCustItemMap[CurRow, 2] = FrmViewNew.ListSubVar;
                        FlxGrdCustItemMap[CurRow, 3] = FrmViewNew.ListSubVar1;   
                        FlxGrdCustItemMap[CurRow, 4] = FrmViewNew.ListSubVar2;
                        FlxGrdCustItemMap[CurRow, 5] = FrmViewNew.ListSubVar3;
                        FlxGrdCustItemMap[CurRow, 6] = FrmViewNew.ListSubVar4;  
                    }
                    else
                    {
                        MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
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
                dt = BL.SelectReworkItemMap("","", "Show", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectReworkItemMap("","", "Fill", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "SelectCheckCode")
            {
                dt = BL.SelectReworkItemMap("","", "Main", "", "");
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
                    SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["ReworkCode"].ToString();
                    SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["ReworkName"].ToString();
                    SFlxGrdMacChkMap[i + 1, 3] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", dt.Rows[i]["OpCode"].ToString());
                    SFlxGrdMacChkMap[i + 1, 4] = "";// SW.SWGet_Name("RetItemName", "Tbl_FlowProcessDt", "RetItemCode", dt.Rows[i]["RetItemCode"].ToString());
                    SFlxGrdMacChkMap[i + 1, 5] = dt.Rows[i]["Type"].ToString();
                }
                SFlxGrdMacChkMap.AutoSizeCols();
            }
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectReworkItemMap("", "","Show", "", "");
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
                            if (SW.ServiceChkRepeatDataTwo("Tbl_ReworkItemHd", "ItemCode", TxtItemCode.Text,"ReworkCode",TxtReworkCode.Text, "This ItemCode and Rework Code") == false)
                            {
                                TxtItemCode.Text = "";
                                TxtReworkCode.Text = "";
                                FlxGrdCustItemMap.Rows.Count = 1;
                                FlxGrdCustItemMap.Rows.Count = 2;
                                TxtItemCode.Focus();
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
                InsertReworkItemMap(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertReworkItemMap(StrFlagtype);
            }
        }

        private void InsertReworkItemMap(String Type)
        {
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("OpNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Type", typeof(String)));          
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("OpNoRev", typeof(int)));

            DtData.Columns.Add(new DataColumn("OpName", typeof(String)));
            DtData.Columns.Add(new DataColumn("BinRequired", typeof(int)));
            DtData.Columns.Add(new DataColumn("BarCodeRequired", typeof(int)));
            DtData.Columns.Add(new DataColumn("Inspection", typeof(int)));
            DtData.Columns.Add(new DataColumn("BinQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));

            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["ItemCode"] = TxtItemCode.Text;
                DRow["OpCode"] = Convert.ToString(FlxGrdCustItemMap[i, "OpCode"]);
                DRow["RetItemCode"] = Convert.ToString(FlxGrdCustItemMap[i, "RetItemCode"]);
                DRow["OpNo"] = Convert.ToDouble(i) * 10; //Convert.ToString(FlxGrdCustItemMap[i, "OpNo"]);
                DRow["Type"] = Convert.ToString(FlxGrdCustItemMap[i, "Type"]);              
                DRow["SINO"] = Convert.ToInt32(i);
                DRow["OpNoRev"] = Convert.ToDouble(i) * 10;
                DRow["Remarks"] = Convert.ToString(FlxGrdCustItemMap[i, "Remarks"]);
                if (Convert.ToBoolean(FlxGrdCustItemMap[i, "BinRequired"]) == true)
                {
                    DRow["BinRequired"] = "1";
                }
                else
                {
                    DRow["BinRequired"] = "0";
                }

                if (Convert.ToBoolean(FlxGrdCustItemMap[i, "BarCodeRequired"]) == true)
                {
                    DRow["BarCodeRequired"] = "1";
                }
                else
                {
                    DRow["BarCodeRequired"] = "0";
                }

                if (Convert.ToBoolean(FlxGrdCustItemMap[i, "Inspection"]) == true)
                {
                    DRow["Inspection"] = "1";
                }
                else
                {
                    DRow["Inspection"] = "0";
                }

                DRow["BinQty"] = Convert.ToString(FlxGrdCustItemMap[i, "BinQty"]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt.Rows.Clear();

            dt = BL.InsertReworkItemMap(TxtItemCode.Text,TxtReworkCode.Text, Type, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(),txtReworkName.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;                
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Quality", "Rework Vs Item Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Show");
                FillGrid("Fill");
                TxtItemCode.Focus();
                TxtReworkCode.ReadOnly = false;
                BtnSubmit.Enabled = true;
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
                SW.SetFunctionalrights("Quality", "Rework Vs Item Mapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid("Show");
                TxtItemCode.Focus();
                TxtReworkCode.ReadOnly = true;
                BtnSubmit.Enabled = true;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSItemCode.Clear();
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
            if (TxtSItemCode.Text != "Press F1 For Choose")
            {
                FillGrid("Textchanged");  
            }
        }

        private void TxtSSubGroupName_Leave(object sender, EventArgs e)
        {
            if (TxtSItemCode.Text.Length == 0)
            {
                TxtSItemCode.Text = "Press F1 For Choose";
                TxtSItemCode.ForeColor = Color.LightGray;
            }   
        }
        private void WaterMark()
        {
            //TxtSMacCode.ForeColor = Color.LightGray;
            //TxtSMacCode.Text = "Press F1 For Choose";
        }

        public void DisplayHeaderTable(String ItemCode, String ReworkCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectReworkItemMap(ItemCode,ReworkCode, "SelectHd", "", "");
            if (dt.Rows.Count > 0)
            {
               /// TxtItemCode.Text = dt.Rows[0]["ItemCode"].ToString();
                TxtReworkCode.Text = dt.Rows[0]["ReworkCode"].ToString();
                txtReworkName.Text = dt.Rows[0]["ReworkName"].ToString();
                TxtReworkCode.ReadOnly = true;
            }
        }

        public void DisplayDt( String ItemCode,String ReworkCode,String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectReworkItemMap(ItemCode,ReworkCode, Type, "", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, 1] = DT.Rows[i]["OpCode"].ToString();
                    FlxGrdCustItemMap[i + 1, 2] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", DT.Rows[i]["OpCode"].ToString());
                    FlxGrdCustItemMap[i + 1, 3] = DT.Rows[i]["RetItemCode"].ToString();
                    FlxGrdCustItemMap[i + 1, 4] = SW.SWGet_Name("RetItemName", "Tbl_FlowProcessDt", "RetItemCode", DT.Rows[i]["RetItemCode"].ToString());
                    FlxGrdCustItemMap[i + 1, 5] = DT.Rows[i]["OpNo"].ToString();
                    FlxGrdCustItemMap[i + 1, 6] = DT.Rows[i]["Type"].ToString();

                    if (DT.Rows[i]["BinRequired"].ToString() == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 7] = 1;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 7] = 0;
                    }
                    FlxGrdCustItemMap[i + 1, 8] = DT.Rows[i]["BinQty"].ToString();
                    if (DT.Rows[i]["BarCodeRequired"].ToString() == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 9] = 1;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 9] = 0;
                    }
                    FlxGrdCustItemMap[i + 1, 11] = DT.Rows[i]["Remarks"].ToString();
                    if (DT.Rows[i]["Inspection"].ToString() == "1")
                    {
                        FlxGrdCustItemMap[i + 1, 10] = 1;
                    }
                    else
                    {
                        FlxGrdCustItemMap[i + 1, 10] = 0;
                    }


                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }

        private void TxtCheckCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TxtItemCode.ReadOnly = false;
            }
            else
            {
                TxtItemCode.ReadOnly = true;
            }
        }

        
        private void BtnGet_Click(object sender, EventArgs e)
        { 
            if (TxtSItemCode.Text != "")
            {
                SFlxGrdMacChkMap.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.SelectReworkItemMap(ItemCode,Rework, "SelectHdPart", "", "");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        SFlxGrdMacChkMap.Rows.Add();
                        SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                        SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["ReworkCode"].ToString();
                        SFlxGrdMacChkMap[i + 1, 3] = SW.SWGet_Name("OperationName","Tbl_Operation","OperationCode", dt.Rows[i]["OpCode"].ToString());
                        SFlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("RetItemName", "Tbl_FlowProcessDt", "RetItemCode", dt.Rows[i]["RetItemCode"].ToString());
                        SFlxGrdMacChkMap[i + 1, 5] = dt.Rows[i]["Type"].ToString();
                    }
                }
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
            
        }

        private void TxtMacNo_Validated(object sender, EventArgs e)
        {
            if (TxtItemCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ServiceChkRepeatData("Tbl_CustItemHd", "CustomerCode", TxtItemCode.Text, "") == false)
                    {
                        TxtItemCode.Text = "";
                        TxtItemCode.Focus();
                    }
                }
            }
        }

        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMacChkMap.MouseRow > 0)
            {
                   int selectedRow = SFlxGrdMacChkMap.Row;

                    if (SFlxGrdMacChkMap.ColSel == 6)
                    {
                        SW.SetFunctionalrights("Quality", "Rework Vs Item Mapping");
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, "Update");
                        TxtItemCode.ReadOnly = true;
                        ItemCode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]);
                        DisplayHeaderTable(ItemCode,Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "SelectHd");
                        DisplayDt(ItemCode, Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "SelectDt");
                        TbCtrlMacChkMap.SelectedTab = Add;
                        SFlxGrdMacChkMap.Col = 1;
                        FlxGrdCustItemMap.Col = 2;
                       
                    }

                    else if (SFlxGrdMacChkMap.ColSel == 7)
                    {

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        SFlxGrdMacChkMap.Col = 1;
                        if (SW.ChkReverseDataThree("This ItemCode And ReworkCode", "Tbl_ReworkJobCardHd", "ItemCode", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]),"ReworkCode",Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "","", "Rework JobCard"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                SW.SetFunctionalrights("Quality", "Rework Vs Item Mapping");
                                //SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DisplayHeaderTable(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "SelectHd");
                                DisplayDt(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "SelectDt");

                                DeleteDtData = BL.SelectReworkItemMap(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]),Convert.ToString(SFlxGrdMacChkMap[selectedRow, 2]), "Delete", "", "");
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
            }
        }



        private void TbCtrlMacChkMap_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlMacChkMap.SelectedTab.Text == "Edit")
            {
                FillGrid("Show");
                FillGrid("Fill");
                if (Convert.ToDouble(FlxGrdCustItemMap.Rows.Count) > 1)
                {
                    TxtSItemCode.Clear();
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
                FrmV.ShowDialog(this);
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
                    FrmV.ShowDialog(this);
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
                FrmV.ShowDialog(this);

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
                    Callsearch("Op");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
                    FrmV.Show(this);
                }
            }
        }

        private void FlxGrdCustItemMap_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlxGrdCustItemMap.MouseRow != 0 && FlxGrdCustItemMap.MouseCol != 0)
            {
                if (TxtItemCode.Text != "")
                {
                    if (FlxGrdCustItemMap.ColSel == 1)
                    {
                        Callsearch("Op");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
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
                    Callsearch("Op");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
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
            Callsearch("Rework");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Rework");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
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
                Callsearch("Rework");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "ReworkItemMap");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void FrmCustItemMap_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Rework Vs Item Mapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdCustItemMap.Rows.Count = 2;
            SW.SWFormColor(this);
          
            CmbPageSize.SelectedIndex = 0;
            TxtPageNo.Text = "1";

            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
                //FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                TxtPageNo.Text = "1";
                //FillGrid("Fill");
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
                //FillGrid("Fill");
                BtnSubmit.Enabled = true;
            }
            new FormBorderizer(this.Controls);
            TxtItemCode.Focus();
            WaterMark();
        }

        private void FrmCustItemMap_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Quality", "Rework Vs Item Mapping");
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

        private void TxtCustName_Leave(object sender, EventArgs e)
        {
            if (SW.ChkRepeatDataTwo("Tbl_ReworkItemHd", "ItemCode", TxtItemCode.Text, "ReworkCode", TxtReworkCode.Text) ==false)
            {
                TxtReworkCode.Clear();
                return;
            }
        }  
    }
}
