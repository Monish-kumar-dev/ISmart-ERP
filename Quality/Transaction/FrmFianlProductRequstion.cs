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

namespace SWOT_MFG
{
    public partial class FrmFianlProductRequstion : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo; 
        String com;
        DataTable DtInsert = new DataTable();
        string Count = "";

        public FrmFianlProductRequstion()
        {
            InitializeComponent();
        }

        private void FrmFianlProductRequstion_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Final Product Requisition");
            StrAction = "Save";
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Enabled = true;
            TxtLocationName.Enabled = false;
            TxtRequestNo.Enabled = false;
            TxtAccYear.Enabled = false;
            TxtSLocName.Enabled = false;
            DTP.Enabled = false;
            SW.SWCntrlsClear(this);
            TxtReqBy.Text = MdlAuto.StrUserName;
            TxtReqBy.Enabled = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("FinalProductCallsearch", "LocationCode", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                    case "PartNo":
                        SW.SWComSearch("FinalProductCallsearch", "PartNo", "PartNo", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "SLocation":
                        SW.SWComSearch("FinalProductCallsearch", "SLocation", "SLocation", "", "", "", "", "", "", "", "", "");
                        break;

                    case "SRequestNo":
                        SW.SWComSearch("FinalProductCallsearch", "SRequestNo", "SRequestNo", TxtSLocCode.Text, TxtSItemCode.Text, DTP1.Text, DTP2.Text, "", "", "", "", "");
                        break;

                    case "RequestBy":
                        SW.SWComSearch("FinalProductCallsearch", "RequestBy", "RequestBy", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "SItemCode":
                        SW.SWComSearch("FinalProductCallsearch", "SItemCode", "SItemCode", TxtSLocCode.Text, TxtSRequestNo.Text, "", "", "", "", "", "", "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        CodeGen();
                        break;

                    case "RequestBy":
                        TxtReqBy.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmViewNew.listvar;
                        TxtSLocName.Text = FrmViewNew.ListSubVar;
                        break;


                    case "SRequestNo":
                        TxtSRequestNo.Text = FrmViewNew.listvar;
                        break;

                    case "SItemCode":
                        TxtSItemCode.Text = FrmViewNew.listvar;
                        TxtSItemName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "PartNo":
                        int RowCount = FlxFRProduct.Rows.Count;
                        if ((FlxFRProduct.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(FlxFRProduct, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {
                            RowCount = FlxFRProduct.Rows.Count;
                            FlxFRProduct[RowCount - 1, 1] = FrmViewNew.listvar;
                            FlxFRProduct[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                            FlxFRProduct[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                            FlxFRProduct[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                           
                        }

                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        //FlxFRProduct.AutoSizeCols();
                        SW.SWRowHeaderNocomp(FlxFRProduct);
                    }
                    else
                    {
                        int selectedRow = FlxFRProduct.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(FlxFRProduct, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                        {

                            FlxFRProduct[selectedRow, 1] = FrmViewNew.listvar;
                            FlxFRProduct[selectedRow, 2] = FrmViewNew.ListSubVar;
                            FlxFRProduct[selectedRow, 3] = FrmViewNew.ListSubVar1;
                            FlxFRProduct[selectedRow, 4] = FrmViewNew.ListSubVar2;
                         }
                        else
                        {
                            MessageBox.Show("This Itemcode Already Exist", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlxFRProduct);
                    }
                    
                    break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {

                        TxtAccYear.Text = MdlAuto.StrAccYearNew;
                        string result = TxtAccYear.Text.Substring(2, 3);
                        string result1 = TxtAccYear.Text.Substring(7, 2);
                        IncNo = SW.SWGetMaxCode("Tbl_FRProduct", "IncNo", "", "AccYear", TxtAccYear.Text, "");
                        TxtRequestNo.Text = "FR" + Convert.ToString(string.Format("{0:D5}", IncNo)) + "/" + result + result1;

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
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("LocationCode Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtLocationCode.Focus();
                    return;
                }
                
                if (SW.SWFlxGridValidate(FlxFRProduct))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);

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
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {

                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Delete")
                {
                    FlagType = "Delete";
                    InsertTable(FlagType);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            if (StrAction == "Update")
            {
                TxtAccYear.Text = MdlAuto.StrAccYearNew;
                string result = TxtAccYear.Text.Substring(2, 3);
                string result1 = TxtAccYear.Text.Substring(7, 2);
                com = "FR" + TxtRequestNo.Text + "/" + result + result1;
            }
            else
            {
                com = TxtRequestNo.Text;
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("RequestQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < FlxFRProduct.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["PartNo"] = Convert.ToString(FlxFRProduct[i, 1]);
                DRow["PartName"] = Convert.ToString(FlxFRProduct[i, 2]);
                DRow["CustomerPartNo"] = Convert.ToString(FlxFRProduct[i, 3]);
                DRow["StockQty"] = Convert.ToString(FlxFRProduct[i, 4]);
                DRow["RequestQty"] = Convert.ToString(FlxFRProduct[i, 5]);
                DRow["Remarks"] = Convert.ToString(FlxFRProduct[i, 6]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DataTable DtInsert = new DataTable();
            DtInsert = BL.FinalProductRequsition1(TxtLocationCode.Text, com, DTP.Text, TxtAccYear.Text, TxtReqBy.Text, TxtRemarks.Text, IncNo, MdlAuto.StrUserName, SW.SWDateNow(), FlagType, DtAllocate);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            DtData.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxFRProduct.Rows.Count = 1;
            FlxFRProduct.Rows.Count = 2;
        }

        private void FlxFRProduct_DoubleClick(object sender, EventArgs e)
        {
            if (FlxFRProduct.ColSel == 1)
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
            }
        }

        private void FlxFRProduct_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(FlxFRProduct);
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxFRProduct);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlxFRProduct.ColSel == 1)
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                    FrmV.ShowDialog(this);
                }
            }
           
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxFRProduct, FlxFRProduct.Cols.Count, 13);
            }
        }

        private void FlxFRProduct_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (FlxFRProduct.ColSel == 1)
                    {
                        Callsearch("PartNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.FinalProductRequsition(TxtSLocCode.Text,TxtSRequestNo.Text,"Fill",DTP1.Text,DTP2.Text,TxtSItemCode.Text);
            if (Filldt.Rows.Count > 0)
            {
                FlxSFRProduct.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSFRProduct);
            }
            else
            {
                FlxSFRProduct.DataSource = Filldt;
                FlxSFRProduct.Refresh();
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlxSFRProduct.Rows.Count) > 1)
                {
                    SW.SWCntrlsClear(this);
                    FlxFRProduct.Rows.Count = 1;
                    FlxFRProduct.Rows.Count = 2;
                    DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    TxtSRequestNo.Clear();
                    TxtSLocCode.Clear();
                    TxtSLocName.Clear();
                    TxtSItemCode.Clear();
                    TxtSItemName.Clear();
                    StrAction = "Save";
                    StrAction = "Cancel";
                }

                else
                {
                    SW.SWCntrlsClear(this);
                    FlxFRProduct.Rows.Count = 1;
                    FlxFRProduct.Rows.Count = 2;
                    FillGrid();
                    
                  
                
                }
            }
            else
            {
                if (StrAction == "Cancel")
                {

                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    BtnSubmit.Enabled = true;
                    TxtLocationCode.Focus();
                    CodeGen();
                }
                   
            }
           
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                    FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                    }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SRequestNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SRequestNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SRequestNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxSFRProduct_Click(object sender, EventArgs e)
        {
            if (FlxSFRProduct.MouseRow > 0)
            {
                int selectedRow = FlxSFRProduct.Row;
                if (FlxSFRProduct.RowSel > 0)
                {
                    if (FlxSFRProduct.ColSel == 4)
                    {
                        string sp = (Convert.ToString(FlxSFRProduct[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtRequestNo.Text = sps[0].Substring(2);
                        DataTable count = new DataTable();
                        count = BL.FinalProductRequsition("", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "Count", "", "", "");
                       // Count = "select count(*) Counts from Tbl_FinalInspHd  where IssueNo='Convert.ToString(FlxSFRProduct[selectedRow, 1])'";
                        //if (SW.ChkReverseData("This Request", "Tbl_FIProduct ", "RequestNo", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "", "", "Final Product Issue"))
                        //{
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            DisplayHeaderTable(Convert.ToString(FlxSFRProduct[selectedRow, 1]));
                            DisplayDtTable(Convert.ToString(FlxSFRProduct[selectedRow, 1]));
                            SW.SWFormButtonStatus(this, "Update");
                            tabControl1.SelectedTab = Add;
                            FlxSFRProduct.Col = 1;

                            if (count.Rows.Count > 0)
                            {
                                if (Convert.ToDouble(count.Rows[0]["Counts"]) > 0)
                                {
                                    BtnSubmit.Enabled = false;
                                }

                            }
                       // }

                    }
                    else if (FlxSFRProduct.ColSel == 5)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                    
                            FlxSFRProduct.Col = 1;
                            if (SW.ChkReverseData("This Request", "Tbl_FIProduct ", "RequestNo", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "", "", "Final Product Issue"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    //DeleteDtData = BL.SelectSupEnq("Delete", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");
                                    DeleteDtData = BL.FinalProductRequsition("", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "Delete", "", "","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }
                                    SW.SWCntrlsClear(this);
                                    FillGrid();
                                    FlxSFRProduct.Col = 1;

                                }
                            }
                    }
                }
            }
        }

        public void DisplayHeaderTable(String RequestNo)
        {
            DataTable dt = new DataTable();
            dt = BL.FinalProductRequsition("", RequestNo, "SelectHd","","","");
            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["RequestDate"]) == "")
                {
                    DTP.Text = "";
                }
                else
                {
                    DTP.Text = (Convert.ToDateTime(dt.Rows[0]["RequestDate"]).ToString("dd/MM/yyyy"));
                }
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                TxtReqBy.Text = dt.Rows[0]["RequestBy"].ToString();
                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
            }
        }

        public void DisplayDtTable(string RequestNo)
        {
            FlxFRProduct.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FinalProductRequsition("", RequestNo, "SelectDt","","","");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxFRProduct.Rows.Add();
                    FlxFRProduct[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                    FlxFRProduct[i + 1, 2] = dt.Rows[i]["PartName"].ToString();
                    FlxFRProduct[i + 1, 3] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxFRProduct[i + 1, 4] = dt.Rows[i]["StockQty"].ToString();
                    FlxFRProduct[i + 1, 5] = dt.Rows[i]["RequestQty"].ToString();
                    FlxFRProduct[i + 1, 6] = dt.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxFRProduct);
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.FinalProductRequsition(TxtSLocCode.Text, TxtSRequestNo.Text, "Get",DTP1.Text,DTP2.Text,TxtSItemCode.Text);
            if (Filldt.Rows.Count > 0)
            {
                FlxSFRProduct.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSFRProduct);
            }
            else
            {
                FlxSFRProduct.DataSource = Filldt;
                FlxSFRProduct.Refresh();
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {
                DTP1.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (DTP1.Text != "")
            {
                if (DTP2.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DTP2.Text), Convert.ToDateTime(DTP1.Text), "To Date") == false)
                    {
                        DTP1.Text = "";
                        DTP1.Focus();
                    }
                }
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {
                DTP2.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            if (DTP2.Text != "")
            {
                if (DTP1.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(DTP1.Text), Convert.ToDateTime(DTP2.Text), "From Date") == false)
                    {
                        DTP2.Text = "";
                        DTP2.Focus();
                    }
                }
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.FinalProductRequsition("", "", "ShowAll", "", "","");
            if (Filldt.Rows.Count > 0)
            {
                FlxSFRProduct.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSFRProduct);
            }
            else
            {
                FlxSFRProduct.DataSource = Filldt;
                FlxSFRProduct.Refresh();
            }
        }

        private void TxtReqBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtLocationCode.Text != "")
            //        {
            //            Callsearch("RequestBy");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            MessageBox.Show("LocationCode Should Not Be Empty");
            //        }
            //    }
                
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtReqBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtLocationCode.Text != "")
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("RequestBy");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
            //                FrmV.Show(this);
            //            }
            //        }

            //        else
            //        {
            //            MessageBox.Show("LocationCode Should Not Be Empty");
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtReqBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtLocationCode.Text != "")
            //        {
            //            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //            {
            //                Callsearch("RequestBy");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
            //                FrmV.Show(this);
            //                e.Handled = true;
            //            }
            //        }
            //        else
            //        {
            //            MessageBox.Show("LocationCode Should Not Be Empty");
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Final Product Requisition");
            DtInsert.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxFRProduct.Rows.Count = 1;
            FlxFRProduct.Rows.Count = 2;
            BtnSubmit.Text = "&Submit";
        }

        private void FlxFRProduct_LeaveCell(object sender, EventArgs e)
        {
            //int Selectedrow = FlxFRProduct.Row;
            //if (FlxFRProduct.ColSel == 5)
            //{
            //    if (FlxFRProduct.Rows.Count > 1)
            //    {
            //        Double Stock = (Convert.ToDouble(FlxFRProduct[Selectedrow, 4]));
            //        Double Request = (Convert.ToDouble(FlxFRProduct[Selectedrow, 5]));
            //        if (Request > Stock)
            //        {
            //            MessageBox.Show("Request Qty should Not Greater Than Stock Qty");
            //            FlxFRProduct[Selectedrow, 5] = 0.00;
            //            return;
            //        }
            //    }
                
            //}
            int Selectedrow = FlxFRProduct.Row;
            if (FlxFRProduct.ColSel == 5)
            {
                for(int i =1;i<=FlxFRProduct.Rows.Count - 1;i++)
                {
                    Double Stock = (Convert.ToDouble(FlxFRProduct[i, 4]));
                    Double Request = (Convert.ToDouble(FlxFRProduct[i, 5]));
                    if (Request > Stock)
                    {
                        MessageBox.Show("Request Qty should Not Greater Than Stock Qty");
                        FlxFRProduct[Selectedrow, 5] = 0.00;
                        return;
                    }
                }
            }

        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFianlProductRequstion");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtSLocCode.Text="";
                TxtSLocName.Text="";
                TxtSRequestNo.Text="";
                    TxtSItemCode.Text="";
                    TxtSItemName.Text = "";
        }
    

       
    }
}
