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
    public partial class FrmCustomerVsDocument : Form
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
        DataRow DRow4 = null;
        private string CustomerCode = "";
        public FrmCustomerVsDocument()
        {
            InitializeComponent();
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtCustCode.Focus();
        }


        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "CustDoct":
                    SW.SWComSearch("CustomerDocumentMap", "CUSTOMERITEMMASTER", "CustDoct", "", "", "", "", "", "", "", "", "");
                    break;
                case "Customer":
                    SW.SWComSearch("CustomerDocumentMap", "CustomerMaster", "Customer", "", "", "", "", "", "", "", "", "");
                    break;
                case "DocumentNo":
                    SW.SWComSearch("CustomerDocumentMap", "DocumentNo", "DocumentNo", "", "", "", "", "", "", "", "", "");
                    break;
                    
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "CustDoct":
                    //CustCode = FrmViewNew.listvar;
                    TxtSCustCode.Text = FrmViewNew.listvar;
                    break;

                case "Customer":
                    TxtCustCode.Text = FrmViewNew.listvar;
                    TxtCustName.Text = FrmViewNew.ListSubVar;
                    FlxGrdCustItemMap.Focus();
                    break;
                case "DocumentNo":
                   int CurRow = FlxGrdCustItemMap.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                    {
                        FlxGrdCustItemMap[CurRow, 1] = FrmViewNew.listvar;
                        FlxGrdCustItemMap[CurRow, 2] = FrmViewNew.ListSubVar;
                        FlxGrdCustItemMap[CurRow, 3] = FrmViewNew.ListSubVar1;
                      
                    }
                    else
                    {
                        MessageBox.Show("This Document No Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                    //FlxGrdCustItemMap.Col = 3;
                    break;

            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            if (StrAction == "Save")
            {
                Callsearch("Customer");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
                FrmV.ShowDialog(this);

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
                //if (SW.SWFlxGridValidate(FlxGrdCustItemMap))
                //{
                    if (StrAction == "Save")
                    {
                        //if (SW.ServiceChkRepeatData("Tbl_CustItemHd", "CustomerCode", TxtCustCode.Text, "") == false)
                        //{
                        //    TxtCustCode.Text = "";
                        //    TxtCustName.Text = "";
                        //    FlxGrdCustItemMap.Rows.Count = 1;
                        //    FlxGrdCustItemMap.Rows.Count = 2;
                        //    TxtCustCode.Focus();
                        //    return;

                        //}
                    }
                    if (BtnSubmit.Text != "&Submit")
                    {
                        
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }

                    }
                    else
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                //}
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
            DtData.Columns.Add(new DataColumn("DocumentNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DocumentName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Department", typeof(String)));
            DtData.Columns.Add(new DataColumn("EmailId", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            String EntryDate = SW.SWDateNow().ToString();
            for (int i = 1; i < FlxGrdCustItemMap.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["CustomerCode"] = TxtCustCode.Text;
                DRow["DocumentNo"] = Convert.ToString(FlxGrdCustItemMap[i, "DocumentNo"]);
                DRow["DocumentName"] = Convert.ToString(FlxGrdCustItemMap[i, "DocumentName"]);
                DRow["Department"] = Convert.ToString(FlxGrdCustItemMap[i, "Department"]);
                DRow["EmailId"] = Convert.ToString(FlxGrdCustItemMap[i, "EmailId"]);
                DRow["SINO"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            dt.Rows.Clear();


            DtAllocate4 = DtData4;
            dt = BL.InsertCustDocumentMap(TxtCustCode.Text, Type, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), DtAllocate4);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                DtData4.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Vs Document");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid("Show");
                FillGrid("Fill");
                TxtCustCode.Focus();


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
                SW.SetFunctionalrights("Marketing", "Customer Vs Document");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxGrdCustItemMap.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 2;
                DtData4.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                FillGrid("Show");
                TxtCustCode.Focus();
            }
        }
        private void FillGrid(string Event)
        {

            con = SW.SwotConnection();
            con.Open();
            DataTable dt = new DataTable();

            if (Event == "Show")
            {
                dt = BL.SelectCustDocutMap("", "Show", "", "");
            }
            else if (Event == "Fill")
            {
                dt = BL.SelectCustDocutMap("", "Fill", CurrentPageIndex.ToString(), "");
            }
            else if (Event == "SelectCheckCode")
            {
                dt = BL.SelectCustDocutMap("", "Main", "", "");
            }

            FillData(dt);
        }
        private void FillData(DataTable dt)
        {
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
           

        }

        private void FlxGrdCustItemMap_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if (FlxGrdCustItemMap.MouseRow != 0 && FlxGrdCustItemMap.MouseCol != 0)
            {
                if (TxtCustCode.Text != "")
                {
                    if (FlxGrdCustItemMap.ColSel == 1)
                    {
                        Callsearch("DocumentNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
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
                    Callsearch("DocumentNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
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

        private void FlxGrdCustItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlxGrdCustItemMap.Row;
            if (FlxGrdCustItemMap.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("DocumentNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
                    FrmV.Show(this);
                }
            }
        }

        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("CustDoct");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustDoct");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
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
                Callsearch("CustDoct");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerDocumentMap");
                FrmV.ShowDialog(this);
            }
            e.Handled = true;
        }

        private void TbCtrlMacChkMap_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TbCtrlMacChkMap.SelectedTab.Text == "Edit")
            {
                FillGrid("Fill");
                if (Convert.ToDouble(FlxGrdCustItemMap.Rows.Count) > 1)
                {
                    TxtSCustCode.Clear();
                    StrAction = "Cancel";
                    FillGrid("Fill");
                }
                else
                {
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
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

        private void BtnGet_Click(object sender, EventArgs e)
        {
            if (TxtSCustCode.Text != "")
            {
                DataTable dt = new DataTable();
                dt = BL.SelectCustDocutMap(CustCode, "SelectHdPart", "", "");
                if (dt.Rows.Count > 0)
                {

                    SFlxGrdMacChkMap.DataSource = dt;
                    SW.SWRowHeaderNocomp(SFlxGrdMacChkMap);
                }

            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSCustCode.Clear();
            FillGrid("Show");
        }
        public void DisplayHeaderTable(String CustCode, String Type)
        {
            DataTable dt = new DataTable();
            dt = BL.SelectCustDocutMap(CustCode, "SelectHd", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtCustCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_CustItemDt", "CustomerCode", CustCode);
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", CustCode);
                //String abc = SW.SWGet_Name("ChkMultiple", "Tbl_CustItemHd", "CustomerCode", CustCode);
                //if (Convert.ToString(abc) == "1")
                //{
                //    ChkMultiple.Checked = true;
                //}
                //else
                //{
                //    ChkMultiple.Checked = false;
                //}
            }
        }

        public void DisplayDt(String CustCode, String Type)
        {
            DataTable DT = new DataTable();
            DT = BL.SelectCustDocutMap(CustCode, Type, "", "");
            FlxGrdCustItemMap.Rows.Count = 1;
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxGrdCustItemMap.Rows.Add();
                    FlxGrdCustItemMap[i + 1, "DocumentNo"] = DT.Rows[i]["DocumentNo"].ToString();
                    FlxGrdCustItemMap[i + 1, "DocumentName"] = DT.Rows[i]["DocumentName"].ToString();
                    FlxGrdCustItemMap[i + 1, "Department"] = DT.Rows[i]["Department"].ToString();
                    FlxGrdCustItemMap[i + 1, "EmailId"] = DT.Rows[i]["EmailId"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
        }
        private void SFlxGrdMacChkMap_MouseClick(object sender, MouseEventArgs e)
        {
            if (SFlxGrdMacChkMap.MouseRow > 0)
            {
                int selectedRow = SFlxGrdMacChkMap.Row;

                if (SFlxGrdMacChkMap.ColSel == 4)
                {
                    StrAction = "Update";
                    SW.SWFormButtonStatus(this, "Update");
                    TxtCustCode.ReadOnly = true;
                    CustomerCode = Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]);
                    DisplayHeaderTable(CustomerCode, "SelectHd");
                    DisplayDt(CustomerCode, "SelectDt");
                    //DisplayDtRate(CustomerCode, "SelectDtRate");
                    TbCtrlMacChkMap.SelectedTab = Add;
                    SFlxGrdMacChkMap.Col = 1;
                    FlxGrdCustItemMap.Col = 2;
                }

                else if (SFlxGrdMacChkMap.ColSel == 5)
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
                            SW.SetFunctionalrights("Marketing", "Customer Vs Document");
                            //SW.SWCntrlsClear(this);
                            StrAction = "Save";
                            SW.SWFormButtonStatus(this, "Save");
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DisplayHeaderTable(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectHd");
                            DisplayDt(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "SelectDt");

                            DeleteDtData = BL.SelectCustDocutMap(Convert.ToString(SFlxGrdMacChkMap[selectedRow, 1]), "Delete", "", "");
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
                                    FillGrid("Fill");
                                    FlxGrdCustItemMap.Col = 2;
                                }
                                else
                                {
                                    FillGrid("Show");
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

        private void FrmCustomerVsDocument_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Customer Vs Document");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            FlxGrdCustItemMap.Rows.Count = 2;
            SW.SWFormColor(this);
        }

    }
}
