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
    public partial class FrmCustNotSaleItemMap : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable dt = new DataTable();
        SqlConnection con;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        private static string CustCode = "";
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow2 = null;
        DataRow DRow4 = null;
        private string CustomerCode = "";
        public FrmCustNotSaleItemMap()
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
                case "CustItemMap":
                    SW.SWComSearch("CustomerNotSaleItemMap", "CUSTOMERITEMMASTER", "CustItemMap", "", "", "", "", "", "", "", "", "");
                    break;
                case "FgItem":
                    SW.SWComSearch("CustomerNotSaleItemMap", "CUSTOMERITEMMASTER", "FgItem", "", "", "", "", "", "", "", "", "");
                    break;
                case "Customer":
                    SW.SWComSearch("CustomerNotSaleItemMap", "CustomerMaster", "Customer", "", "", "", "", "", "", "", "", "");
                    break;
                case "Group":
                    int FixRow = FlxGrdCustItemMap.RowSel;
                    SW.SWComSearch("CustomerNotSaleItemMap", "MAINGROUP", "Group", Convert.ToString(FlxGrdCustItemMap[FixRow, 3]), "", "", "", "", "", "", "", "");
                    break;
                case "Item":
                    int Row = FlxGrdCustItemMap.RowSel;
                    SW.SWComSearch("CustomerNotSaleItemMap", "ITEMMASTER", "Item", Convert.ToString(FlxGrdCustItemMap[Row, 1]), TxtCustCode.Text, "", "", "", "", "", "", "");
                    break;
                case "Partno":
                    SW.SWComSearch("CustomerNotSaleItemMap", "CustPartNoFind", "Partno", TxtCustCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "ItemNotSale":
                    SW.SWComSearch("CustomerNotSaleItemMap", "ITEMNOTSALE", "ItemNotSale", TxtFgitemcode.Text, "", "", "", "", "", "", "", "");
                    break;   
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CustItemMap":
                    CustCode = FrmViewNew.listvar;
                    TxtSCustCode.Text = FrmViewNew.ListSubVar;
                    break;

                case "Customer":
                    TxtCustCode.Text = FrmViewNew.listvar;
                    TxtCustName.Text = FrmViewNew.ListSubVar;
                    FlxGrdCustItemMap.Focus();
                    break;

                case "Group":
                    int CurRow = FlxGrdCustItemMap.RowSel;
                    FlxGrdCustItemMap[CurRow, 1] = FrmViewNew.listvar;
                    FlxGrdCustItemMap[CurRow, 2] = FrmViewNew.ListSubVar;                  
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    //FlxGrdCustItemMap.Col = 3;
                    break;
                case "ItemNotSale":
                    CurRow = FlexNotSaleItem.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlexNotSaleItem, FrmViewNew.listvar, 3))
                    {
                        FlexNotSaleItem[CurRow, 3] = FrmViewNew.listvar;
                        FlexNotSaleItem[CurRow, 4] = FrmViewNew.ListSubVar;
                        FlexNotSaleItem[CurRow, 5] = FrmViewNew.ListSubVar1;
                        FlexNotSaleItem[CurRow, 9] = FrmViewNew.ListSubVar2;

                        //FlexNotSaleItem[CurRow, 1] = SW.SWGet_Name("MainGroup", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                        //FlexNotSaleItem[CurRow, 2] = SW.SWGet_Name("MainGroupName", "Tbl_maingroup", "MainGroupCode", Convert.ToString(FlxGrdCustItemMap[CurRow, 1]));
                    }
                    else
                    {
                        MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlexNotSaleItem);
                    //FlxGrdCustItemMap.Col = 3;
                    break;

                case "Item":
                    CurRow = FlxGrdCustItemMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 3))
                    {
                        FlxGrdCustItemMap[CurRow, 3] = FrmViewNew.listvar;
                        FlxGrdCustItemMap[CurRow, 4] = FrmViewNew.ListSubVar;
                        FlxGrdCustItemMap[CurRow, 5] = FrmViewNew.ListSubVar1;   
                      //  FlxGrdCustItemMap[CurRow, 9] = FrmViewNew.ListSubVar3;

                        FlxGrdCustItemMap[CurRow, 1] = SW.SWGet_Name("MainGroup", "Tbl_ItemHd", "ItemCode", FrmViewNew.listvar);
                        FlxGrdCustItemMap[CurRow, 2] = SW.SWGet_Name("MainGroupName", "Tbl_maingroup", "MainGroupCode", Convert.ToString(FlxGrdCustItemMap[CurRow, 1]));
                    }
                    else
                    {
                        MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    FlxGrdCustItemMap.Col = 3;
                    break;
                case "Partno":
                    TxtPartScode.Text = FrmViewNew.listvar;
                    break;
            }
        }

        private void FillGrid( string Event)
        {

            con = SW.SwotConnection();
            con.Open();
           // SFlxGrdMacChkMap.Rows.Count = 1;
            DataTable dt = new DataTable();
            
            if (Event == "Show")
            {
                dt = BL.SelectNotCustItemMap("", "Show", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectNotCustItemMap("", "Fill", CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            else if (Event == "SelectCheckCode")
            {
                dt = BL.SelectCustItemMap("", "Main", "", "");
            }

            FillData(dt);            
        }
        private void FillData(DataTable dt)
        {
            //SFlxGrdMacChkMap.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                SFlxGrdMacChkMap.DataSource = dt;
                SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
            }
            else
            {
                SFlxGrdMacChkMap.DataSource = dt;
                SFlxGrdMacChkMap.Refresh();
            }
                //for (int i = 0; i < dt.Rows.Count; i++)
                //{
                //    SFlxGrdMacChkMap.Rows.Add();
                //    SFlxGrdMacChkMap[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["CustomerCode"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 2] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[i]["CustomerCode"].ToString());
                //    SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                //    //SFlxGrdMacChkMap[i + 1, 4] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                //    //SFlxGrdMacChkMap[i + 1, 5] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                //    SFlxGrdMacChkMap[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 5] = dt.Rows[i]["ItemName"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                //    SFlxGrdMacChkMap[i + 1, 7] = SW.SWGet_Name("Uom", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                //}
            
        }

        private void CalculateTotalPages(int PageSize)
        {
            dt = BL.SelectNotCustItemMap("", "Show", "", "");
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
                    ChkRev.Visible = true;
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
                            if (SW.ServiceChkRepeatData("Tbl_CustNotSaleItemHd", "CustomerCode", TxtCustCode.Text, "") == false)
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
                            if (ChkRev.Checked != true)
                            {
                                MessageBox.Show("Please Tick the Revision");
                                return;
                            }
                            if (ChkRev.Checked == true && TxtRevRec.Text == "")
                            {
                                MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                                TxtRevRec.Focus();
                                return;
                            }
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
            DataTable dt = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            //DtData.Columns.Add(new DataColumn("MainGroup", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            //DtData.Columns.Add(new DataColumn("AmorQty", typeof(String)));
            //DtData.Columns.Add(new DataColumn("AmorRate", typeof(String)));  
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["CustomerCode"] = TxtCustCode.Text;
                //DRow["MainGroup"] = Convert.ToString(FlxGrdCustItemMap[i, "MainGroupCode"]);
                DRow["ItemCode"] = Convert.ToString(FlxGrdCustItemMap[i, "ItemCode"]);
                DRow["ItemName"] = Convert.ToString(FlxGrdCustItemMap[i, "ItemName"]);
                DRow["CustomerPartNo"] = Convert.ToString(FlxGrdCustItemMap[i, "CustomerPartNo"]);
                //DRow["Rate"] = Convert.ToString(FlxGrdCustItemMap[i, "Rate"]);
                //DRow["AmorQty"] = Convert.ToString(FlxGrdCustItemMap[i, "AmorQty"]);
                //DRow["AmorRate"] = Convert.ToString(FlxGrdCustItemMap[i, "AmorRate"]);   
                DRow["SINO"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt.Rows.Clear();

            int sChkDefault;
            if (ChkMultiple.Checked == true)
            {
                sChkDefault = 1;
            }
            else
            {
                sChkDefault = 0;
            }
            string Srevflag = "";
            if (ChkRev.Checked == true)
            {
                Srevflag = "1";
            }
            else
            {
                Srevflag = "0";
            }

            DtAllocate4 = DtData4;
            DtAllocate2 = DtData2;
            dt = BL.InsertCustNotSaleItemMap(TxtCustCode.Text, Type, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(),
            Convert.ToString(sChkDefault), DtAllocate4, Srevflag, txtCustRev.Text, txtRevDt.Text, TxtRevRec.Text, DtAllocate2);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                DtData4.Rows.Clear();
                DtData2.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Vs Not Sale Item Mapping");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Show");
                FillGrid("Fill");
                TxtCustCode.Focus();
                TxtPartScode.Visible = false;
                label1.Visible = false;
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
                SW.SetFunctionalrights("Marketing", "Customer Vs Not Sale Item Mapping");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                //DtData4.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid("Show");
                TxtCustCode.Focus();
                TxtPartScode.Visible = false;
                label1.Visible = false;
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

        public void DisplayHeaderTable(String CustCode,String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectNotCustItemMap(CustCode, "SelectHd", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtCustCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_CustItemDt", "CustomerCode", CustCode);
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", CustCode);
                String abc = SW.SWGet_Name("ChkMultiple", "Tbl_CustItemHd", "CustomerCode", CustCode);
                if (Convert.ToString(abc) == "1")
                {
                    ChkMultiple.Checked = true;
                }
                else
                {
                    ChkMultiple.Checked = false;
                }   
            }
        }

        public void DisplayDt( String CustCode,String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectNotCustItemMap(CustCode, Type, "", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    //FlxGrdCustItemMap[i + 1, "MainGroupCode"] = DT.Rows[i]["MainGroup"].ToString();
                   // FlxGrdCustItemMap[i + 1, "MainGroupName"] = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", DT.Rows[i]["MainGroup"].ToString());
                    FlxGrdCustItemMap[i + 1, "ItemCode"] = DT.Rows[i]["ItemCode"].ToString();
                   // FlxGrdCustItemMap[i + 1, "AmorQty"] = DT.Rows[i]["AmorQty"].ToString();
                    //FlxGrdCustItemMap[i + 1, "AmorRate"] = DT.Rows[i]["AmorRate"].ToString();
                    FlxGrdCustItemMap[i + 1, "CustomerPartNo"] = DT.Rows[i]["CustomerPartNo"].ToString();
                    FlxGrdCustItemMap[i + 1, "ItemName"] = DT.Rows[i]["ItemName"].ToString();
                   // FlxGrdCustItemMap[i + 1, "Rate"] = DT.Rows[i]["Rate"].ToString();
                   // FlxGrdCustItemMap[i + 1, "UomCode"] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }
        public void DisplayDtRate(String CustCode, String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectNotCustItemMap(CustCode, Type, "", "");
            if (DT.Rows.Count > 0)
            {
                DtData4 = DT.Copy();
            }
        }
        public void Displayinner(String CustCode, String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectNotCustItemMap(CustCode, Type, "", "");
            if (DT.Rows.Count > 0)
            {
                DtData2 = DT.Copy();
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
                dt = BL.SelectNotCustItemMap(CustCode, "SelectHdPart", "", "");
                if (dt.Rows.Count > 0)
                {

                    SFlxGrdMacChkMap.DataSource = dt;
                    SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
                }
                
                  /*  for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        SFlxGrdMacChkMap.Rows.Add();
                        SFlxGrdMacChkMap[i + 1, 1] = dt.Rows[i]["CustomerCode"].ToString();
                        SFlxGrdMacChkMap[i + 1, 2] = dt.Rows[i]["CustomerName"].ToString();
                        SFlxGrdMacChkMap[i + 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                        SFlxGrdMacChkMap[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString(); //SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                        SFlxGrdMacChkMap[i + 1, 5] = dt.Rows[i]["ItemName"].ToString();
                        SFlxGrdMacChkMap[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                        SFlxGrdMacChkMap[i + 1, 7] = dt.Rows[i]["UOM"].ToString(); 
                    } */
                
            }
            
        }

        private void TxtMacNo_Validated(object sender, EventArgs e)
        {
            if (TxtCustCode.Text != "")
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ServiceChkRepeatData("Tbl_CustItemHd", "CustomerCode", TxtCustCode.Text, "") == false)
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

                    if (SFlxGrdMacChkMap.ColSel == 8)
                    {
                        SW.SetFunctionalrights("Marketing", "Customer Vs Not Sale Item Mapping");
                        StrAction = "Update";
                        SW.SWFormButtonStatus(this, "Update");
                        TxtCustCode.ReadOnly = true;
                        ChkRev.Visible = true;
                        CustomerCode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]);
                        DisplayHeaderTable(CustomerCode, "SelectHd");
                        DisplayDt(CustomerCode,"SelectDt");
                        Displayinner(CustomerCode, "SelectInner");
                        DisplayDtRate(CustomerCode, "SelectDtRate");
                        TbCtrlMacChkMap.SelectedTab = Add;
                        SFlxGrdMacChkMap.Col = 1;
                        FlxGrdCustItemMap.Col = 2;
                    }

                    else if (SFlxGrdMacChkMap.ColSel == 9)
                    {

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }
                        SFlxGrdMacChkMap.Col = 1;
                        //if (SW.ChkReverseData("This Customer Code", "Tbl_CustPo1Hd", "CustomerCode", Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "", "", "Customer WorkOrder"))
                        //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Vs Not Sale Item Mapping");
                                //SW.SWCntrlsClear(this);
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DisplayHeaderTable(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectHd");
                                DisplayDt(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectDt");

                                DeleteDtData = BL.SelectNotCustItemMap(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "Delete", "", "");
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
//}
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
                    StrAction = "Cancel";
                    TxtPageNo.ReadOnly = false;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    //TxtPageNo.Text = "1";
                    FillGrid("Fill");
                }
                else
                {
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    FlexNotSaleItem.Rows.Count = 1;
                    FlexNotSaleItem.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    TxtPageNo.ReadOnly = true;
                    //TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    FillGrid("Fill");
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    FlexNotSaleItem.Rows.Count = 1;
                    FlexNotSaleItem.Rows.Count = 2;
                }
                TxtPartScode.Visible = true;
                label1.Visible = true;
            }
            else
            {
                if (StrAction == "Cancel")
                {
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    FlexNotSaleItem.Rows.Count = 1;
                    FlexNotSaleItem.Rows.Count = 2;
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
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
                    Callsearch("Customer");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                FrmV.ShowDialog(this);

            }
                     
        }
        private void FillInnerGridNotSaleItem(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtData2")
            {
               // FlexSpecification.Rows.Count = 1;
                FlexNotSaleItem.Rows.Count = 1;
                // String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData2.Rows[inti]["FGItemCode"].ToString() == (TxtFgitemcode.Text)))
                    {
                        FlexNotSaleItem.Rows.Count += 1;
                        FlexNotSaleItem[FlexNotSaleItem.Rows.Count - 1, 3] = DataTab.Rows[inti]["ItemCode"].ToString();
                        FlexNotSaleItem[FlexNotSaleItem.Rows.Count - 1, 5] = DataTab.Rows[inti]["ItemName"].ToString();
                        FlexNotSaleItem[FlexNotSaleItem.Rows.Count - 1, 4] = DataTab.Rows[inti]["CustomerPartNo"].ToString();
                        FlexNotSaleItem[FlexNotSaleItem.Rows.Count - 1, 10] = DataTab.Rows[inti]["Rate"].ToString();
                        FlexNotSaleItem[FlexNotSaleItem.Rows.Count - 1, 9] = SW.SWGet_Name("UOM", "tBL_ITEMHD", "ItemCode", DataTab.Rows[inti]["ItemCode"].ToString());
                        // FlexNotSaleItem[FlexNotSaleItem.Rows.Count - 1, 2] = DataTab.Rows[inti]["Rate"].ToString();
                        intr += 1;
                    }
                    else
                    {
                        if (FlexNotSaleItem.Rows.Count == 1)
                        {
                            FlexNotSaleItem.Rows.Count = 1;
                            FlexNotSaleItem.Rows.Count = 2;
                        }
                    }
                    SW.SWRowHeaderNocomp(FlexNotSaleItem);
                }

            }

        }
        private void FillInnerGridSpec(DataTable DataTab, String st)
        {
          
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData4")
            {
                FlexSpecification.Rows.Count = 1;
               // String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData4.Rows[inti]["PartNo"].ToString() == (TxtPartCode1.Text) &&
                        (DtData4.Rows[inti]["PartName"].ToString() == (TxtCategory.Text))))
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = DataTab.Rows[inti]["Quantity"].ToString();
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 2] = DataTab.Rows[inti]["Rate"].ToString();
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }

            }

        }
        private void FlxGrdCustItemMap_Click(object sender, EventArgs e)
        {
            lblhelp3.Visible = true;
            LblRowInsert.Visible = true;
            lblrow.Visible = false;
            if (FlxGrdCustItemMap.ColSel == 9)
            {
                PnalItemWithoutMapping.Visible = true;
                PnalItemWithoutMapping.BringToFront();
                    int CurrentRow = FlxGrdCustItemMap.RowSel;
                    TxtFgitemcode.Text = Convert.ToString(FlxGrdCustItemMap[CurrentRow, 3]);
                    TxtFgItemName.Text = Convert.ToString(FlxGrdCustItemMap[CurrentRow, 5]);

                    //if (FlexNotSaleItem.Rows.Count == 1)
                    //{
                    //    FlexNotSaleItem.Rows.Count = 1;
                    //    FlexNotSaleItem.Rows.Count = 2;
                    //}
                    if (DtData2.Rows.Count >= 1)
                    {
                        FillInnerGridNotSaleItem(DtData2, "DtData2");
                        //if (FlexNotSaleItem.Rows.Count == 1)
                        //{
                        //    FlexNotSaleItem.Rows.Count = 1;
                        //    FlexNotSaleItem.Rows.Count = 2;
                        //}
                    }
                    else
                    {
                        if (FlexNotSaleItem.Rows.Count == 1)
                        {
                            FlexNotSaleItem.Rows.Count = 1;
                            FlexNotSaleItem.Rows.Count = 2;
                        }
                    }
               
            }

        }

        private void FlxGrdCustItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlxGrdCustItemMap.Row;
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                    FrmV.Show(this);
                }
            }
            if (FlxGrdCustItemMap.ColSel == 3)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                        FrmV.ShowDialog(this);
                    }
                    if (FlxGrdCustItemMap.ColSel == 3)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
                    Callsearch("Group");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                    FrmV.ShowDialog(this);
                }
                if (FlxGrdCustItemMap.ColSel == 3)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
            Callsearch("CustItemMap");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustItemMap");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
                Callsearch("CustItemMap");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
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
            SW.SetFunctionalrights("Marketing", "Customer Vs Not Sale Item Mapping");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdCustItemMap.Rows.Count = 2;
            SW.SWFormColor(this);
            //FillGrid("Show");
            //FillGrid("Fill");
            //CmbPageSize.SelectedIndex = 0;
            FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            //TxtPageNo.Text = "1";
            DataSet dt = new DataSet();
                dt = BL.Salessettingscreen("Selecthd", "");
                int row = dt.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(dt.Tables[0].Rows[0]["MultipleRate"]) == "1")
                    {
                        ChkMultiple.Visible = true;
                        //ChkMultiple.Checked = true;
                    }
                }

            DtData4.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData4.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData4.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData4.Columns.Add(new DataColumn("Quantity", typeof(string)));
            DtData4.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData4.Columns.Add(new DataColumn("SINo", typeof(string)));

            DtData2.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("FGItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData2.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Rate", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("RowNo", typeof(string)));
           

            if (SFlxGrdMacChkMap.Rows.Count > 1)
            {
              //  FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                ///TxtPageNo.Text = "1";
               // FillGrid("Fill");
                FlxGrdCustItemMap.Cols[2].Editor = this.textBox1;
            }
            else
            {
                //FillGrid("Show");
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                //TxtPageNo.Text = "1";
                TxtPageNo.ReadOnly = true;
                BtnFirst.Visible = false;
                BtnLast.Visible = false;
                BtnPrevious.Visible = false;
                BtnNext.Visible = false;
                //TxtPageNo.Text = "1";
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
            SW.SetFunctionalrights("Marketing", "Customer Vs Not Sale Item Mapping");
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

        private void ChkMultiple_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkMultiple.Checked == true)
            {
                int selectedRows = FlxGrdCustItemMap.Row;
                FlxGrdCustItemMap.Cols[6].AllowEditing = false;
            }
            else
            {
                FlxGrdCustItemMap.Cols[6].AllowEditing = true;
            }

        }

        private void FlexSpecification_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexSpecification);
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexSpecification.RowSel;
                int Col = FlexSpecification.ColSel;

                FlexSpecification.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexSpecification);
                SW.SWRowHeaderNocomp(FlexSpecification);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexSpecification, FlexSpecification.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexSpecification);
        }
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlxGrdCustItemMap.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Category = Convert.ToString(FlxGrdCustItemMap[CurrentRow, 5]);
                        string PartCode = Convert.ToString(FlxGrdCustItemMap[CurrentRow, 3]);

                        if ((DtData4.Rows[j - 1]["PartNo"].ToString() == PartCode & DtData4.Rows[j - 1]["PartName"].ToString() == Category))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelnew(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlxGrdCustItemMap.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string Category = Convert.ToString(FlxGrdCustItemMap[CurrentRow, 5]);
                        string PartCode = Convert.ToString(FlxGrdCustItemMap[CurrentRow, 3]);

                        if ((DtData2.Rows[j - 1]["FGItemCode"].ToString() == PartCode ))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnOkSpec_Click(object sender, EventArgs e)
        {
            InnerDataDel1(DtData4);
            for (int j = 1; j < FlexSpecification.Rows.Count; j++)
            {
                DRow4 = DtData4.NewRow();
                DRow4["CustomerCode"] = TxtCustCode.Text;
                DRow4["PartNo"] = TxtPartCode1.Text;
                DRow4["PartName"] = TxtCategory.Text;
                DRow4["Quantity"] = Convert.ToString(FlexSpecification[j, 1]);
                DRow4["Rate"] = Convert.ToString(FlexSpecification[j, 2]);
                DRow4["SINO"] = Convert.ToInt32(j);
                DtData4.Rows.Add(DRow4);
                DtAllocate4 = DtData4;
            }
            PnlSpecification.Visible = false;
            PnlSpecification.SendToBack();
        }

        private void BtnCancelSpec_Click(object sender, EventArgs e)
        {
            PnlSpecification.Visible = false;
            PnlSpecification.SendToBack();
        }

        private void TxtPartScode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Partno");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
            FrmV.ShowDialog(this);
        }

        private void TxtPartScode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Partno");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }

            e.Handled = true;
        }

        private void TxtPartScode_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Partno");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtPartScode_Leave(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(FlxGrdCustItemMap[i + 1, 3]);
                    if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
                    {
                        FlxGrdCustItemMap.Select(i + 1, 3);
                        count = count + 1;
                        /* GrdflxSuppPrice.SetCellStyle(i + 1, 1, NewStyle2);
                         NewStyle2.BackColor = System.Drawing.Color.Tomato;*/
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartScode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String PartNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
                {
                    PartNo = Convert.ToString(FlxGrdCustItemMap[i + 1, 3]);
                    if ((PartNo).ToUpper() == (TxtPartScode.Text).ToUpper())
                    {
                        FlxGrdCustItemMap.Select(i + 1, 3);
                        count = count + 1;
                        /* GrdflxSuppPrice.SetCellStyle(i + 1, 1, NewStyle2);
                         NewStyle2.BackColor = System.Drawing.Color.Tomato;*/
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrpAdd_Enter(object sender, EventArgs e)
        {

        }

        private void TxtItemcode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("FgItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtItemcode_KeyDown(object sender, KeyEventArgs e)
        {

            if ((StrAction == "Save") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FgItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }           
        }

        private void TxtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FgItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                FrmV.ShowDialog(this);

            }
        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {
        }

        private void FlexNotSaleItem_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void FlexNotSaleItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            else if ((int)e.KeyCode == keyCode)
            {
                if (FlexNotSaleItem.ColSel == 3)
                {
                    Callsearch("ItemNotSale");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                    FrmV.ShowDialog(this);
                }
             
            }
            else
            {
                e.SuppressKeyPress = false;
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(FlexNotSaleItem);
                SW.SWRowHeaderNocomp(FlexNotSaleItem);
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexNotSaleItem);
                SW.SWRowHeaderNocomp(FlexNotSaleItem);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexNotSaleItem, FlexNotSaleItem.Cols.Count, 13);
            }
        }

        private void FlexNotSaleItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlexNotSaleItem.Row;
            if (FlexNotSaleItem.ColSel == 3)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ItemNotSale");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                    FrmV.Show(this);
                }
            }
           
        }

        private void FlexNotSaleItem_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlexNotSaleItem.MouseRow != 0 && FlexNotSaleItem.MouseCol != 0)
            {
                if (TxtCustCode.Text != "")
                {
                    if (FlexNotSaleItem.ColSel == 3)
                    {
                        Callsearch("ItemNotSale");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustNotSaleItemMap");
                        FrmV.ShowDialog(this);
                    }
                } 
            }
        }

        private void BtnOkNotSale_Click(object sender, EventArgs e)
        {

            InnerDataDelnew(DtData2);
            for (int j = 1; j < FlexNotSaleItem.Rows.Count; j++)
            {
                DRow2 = DtData2.NewRow(); 
                DRow2["CustomerCode"] = TxtCustCode.Text;
                DRow2["FGItemCode"] = TxtFgitemcode.Text;
                DRow2["ItemCode"] = Convert.ToString(FlexNotSaleItem[j, 3]);
                DRow2["ItemName"] = Convert.ToString(FlexNotSaleItem[j, 5]);
                DRow2["CustomerPartNo"] = Convert.ToString(FlexNotSaleItem[j, 4]);
                DRow2["Rate"] = Convert.ToString(FlexNotSaleItem[j, 10]);
                DRow2["SINO"] = Convert.ToInt32(j);
                DRow2["RowNo"] = Convert.ToInt32(j);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }
            PnalItemWithoutMapping.Visible = false;
            PnalItemWithoutMapping.SendToBack();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PnalItemWithoutMapping.Visible = false;
            PnalItemWithoutMapping.SendToBack();
            //DtData2.Rows.Clear();
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                //CodeGen();
                LblRevNo.Visible = true;
                txtCustRev.Visible = true;
                LblRevDate.Visible = true;
                txtRevDt.Visible = true;
                TxtRevRec.Visible = true;
                LblRevRec.Visible = true;
                LblS3.Visible = true;

                DTP1.Visible = true;
                txtRevDt.Visible = true;
                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                SqlCommand cmd = new SqlCommand("Select Max(RevNo) as 'RevNo' From Tbl_CustNotSaleItemDtRev Where CustomerCode='" + TxtCustCode.Text + "'", con);
                SqlDataReader dr;
                dr = cmd.ExecuteReader();

                while (dr.Read())
                {
                    if (dr["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(dr["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtCustRev.Text = count.ToString();
                dr.Close();
                con.Close();
                txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }

            else
            {
                LblRevNo.Visible = false;
                txtCustRev.Visible = false;
                LblRevDate.Visible = false;
                txtRevDt.Visible = false;
                DTP1.Visible = false;
                txtRevDt.Visible = false;
                TxtRevRec.Visible = false;
                LblRevRec.Visible = false;
                LblS3.Visible = false;
            }

        }

     
    }
}
