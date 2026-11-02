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
    public partial class FrmFinalProductIssue : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
        String com;
        DataTable DtInsert = new DataTable();
        public FrmFinalProductIssue()
        {
            InitializeComponent();
        }

        private void FrmFinalProductIssue_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Final Product Issue");
            StrAction = "Save";
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWFormButtonStatus(this, "Save");
            TxtLocationName.Enabled = false;
            TxtIssueNo.Enabled = false;
            TxtAccYear.Enabled = false;
            TxtRequestDate.Enabled = false;
            TxtSLocName.Enabled = false;
            DTP.Enabled = false;
            SW.SWCntrlsClear(this);
            BtnSubmit.Enabled = true;
            TxtIssueBy.Text = MdlAuto.StrUserName;
            TxtIssueBy.Enabled = false;
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Stores", "Final Product Issue");
            DtInsert.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxFIProduct.Rows.Count = 1;
            FlxFIProduct.Rows.Count = 2;
            BtnSubmit.Text = "&Submit";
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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

                    case "RequestNo":
                        SW.SWComSearch("FinalProductCallsearch", "RequestNo", "RequestNo", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "ReqItem":
                        SW.SWComSearch("FinalProductCallsearch", "ReqItem", "ReqItem", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "SIssueLocation":
                        SW.SWComSearch("FinalProductCallsearch", "SIssueLocation", "SIssueLocation", "", "", "", "", "", "", "", "", "");
                        break;

                    case "SIssueNo":
                        SW.SWComSearch("FinalProductCallsearch", "SIssueNo", "SIssueNo", TxtSLocCode.Text, TxtSItemCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "RequestBy":
                        SW.SWComSearch("FinalProductCallsearch", "RequestBy", "RequestBy", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "IssueBy":
                        SW.SWComSearch("FinalProductCallsearch", "IssueBy", "IssueBy", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "SIssueItemCode":
                        SW.SWComSearch("FinalProductCallsearch", "SIssueItemCode", "SIssueItemCode", TxtSLocCode.Text, TxtSIssueNo.Text, "", "", "", "", "", "", "");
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

                    case "RequestNo":
                        TxtRequestNo.Text = FrmViewNew.listvar;
                        TxtRequestDate.Text = SW.SWGet_Name("RequestDate", "Tbl_FRProduct", "RequestNo", TxtRequestNo.Text);
                        TxtReqBy.Text = SW.SWGet_Name("RequestBy", "Tbl_FRProduct", "RequestNo", TxtRequestNo.Text);
                        DisplayDtTable1(FrmViewNew.listvar);
                        break;

                    case "ReqItem":
                        int RowCount = FlxFIProduct.Rows.Count;
                        RowCount = FlxFIProduct.Rows.Count;
                        if ((FlxFIProduct.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReapted(FlxFIProduct, FrmViewNew.listvar, 1))
                            {
                                RowCount = FlxFIProduct.Rows.Count;
                                FlxFIProduct[RowCount - 1, 1] = FrmViewNew.listvar;
                                FlxFIProduct[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                FlxFIProduct[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                                FlxFIProduct[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                                FlxFIProduct[RowCount - 1, 5] = FrmViewNew.ListSubVar3;
                            }

                            else
                            {
                                MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                            }
                            //FlxFIProduct.AutoSizeCols();
                            SW.SWRowHeaderNocomp(FlxFIProduct);
                        }
                        else
                        {
                            int selectRow1 = FlxFIProduct.Row;
                            if (SW.SWFlexGridCheckReapted(FlxFIProduct, FrmViewNew.listvar, 1))
                            {
                                RowCount = FlxFIProduct.Rows.Count;
                                FlxFIProduct[RowCount - 1, 1] = FrmViewNew.listvar;
                                FlxFIProduct[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                FlxFIProduct[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                                FlxFIProduct[RowCount - 1, 4] = FrmViewNew.ListSubVar2;
                                FlxFIProduct[RowCount - 1, 5] = FrmViewNew.ListSubVar3;
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxFIProduct);
                        }
                        break;

                    case "RequestBy":
                        TxtReqBy.Text = FrmViewNew.listvar;
                        break;

                    case "IssueBy":
                        TxtIssueBy.Text = FrmViewNew.listvar;
                        break;

                    case "SIssueLocation":
                        TxtSLocCode.Text = FrmViewNew.listvar;
                        TxtSLocName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SIssueNo":
                        TxtSIssueNo.Text = FrmViewNew.listvar;
                        break;

                    case "SIssueItemCode":
                        TxtSItemCode.Text = FrmViewNew.listvar;
                        TxtSItemName.Text = FrmViewNew.ListSubVar;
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
                        IncNo = SW.SWGetMaxCode("Tbl_FIProduct", "IncNo", "", "AccYear", TxtAccYear.Text, "");
                        TxtIssueNo.Text = "FI" + Convert.ToString(string.Format("{0:D5}", IncNo)) + "/" + result + result1;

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

                if (SW.SWFlxGridValidate(FlxFIProduct))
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
                com = "FI" + TxtIssueNo.Text + "/" + result + result1;
            }
            else 
            {
                com = TxtRequestNo.Text;
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("RequestQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("IssueQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < FlxFIProduct.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["PartNo"] = Convert.ToString(FlxFIProduct[i, 1]);
                DRow["PartName"] = Convert.ToString(FlxFIProduct[i, 2]);
                DRow["CustomerPartNo"] = Convert.ToString(FlxFIProduct[i, 3]);
                DRow["RequestQty"] = Convert.ToString(FlxFIProduct[i, 4]);
                DRow["StockQty"] = Convert.ToString(FlxFIProduct[i, 5]);
                DRow["IssueQty"] = Convert.ToString(FlxFIProduct[i, 6]);
                DRow["Remarks"] = Convert.ToString(FlxFIProduct[i, 7]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DataTable DtInsert = new DataTable();
            DtInsert = BL.FinalProductIssue1(TxtLocationCode.Text, com, (Convert.ToDateTime(TxtRequestDate.Text).ToString("dd/MM/yyyy")), TxtAccYear.Text, TxtReqBy.Text, TxtIssueBy.Text, IncNo, MdlAuto.StrUserName, SW.SWDateNow(), FlagType, DtAllocate, TxtIssueNo.Text, DTP.Text);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            DtData.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxFIProduct.Rows.Count = 1;
            FlxFIProduct.Rows.Count = 2;
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlxSFIProduct.Rows.Count) > 1)
                {
                    SW.SWCntrlsClear(this);
                    FlxFIProduct.Rows.Count = 1;
                    FlxFIProduct.Rows.Count = 2;
                    DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    TxtSIssueNo.Clear();
                    TxtSLocCode.Clear();
                    TxtSLocName.Clear();
                    StrAction = "Save";

                    StrAction = "Cancel";
                }

                else
                {
                    SW.SWCntrlsClear(this);
                    FlxFIProduct.Rows.Count = 1;
                    FlxFIProduct.Rows.Count = 2;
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
        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.FinalProductIssue(TxtSLocCode.Text, TxtSIssueNo.Text, "Fill", DTP1.Text, DTP2.Text,TxtSItemCode.Text);
            if (Filldt.Rows.Count > 0)
            {
                FlxSFIProduct.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSFIProduct);
            }
            else
            {
                FlxSFIProduct.DataSource = Filldt;
                FlxSFIProduct.Refresh();
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.FinalProductIssue(TxtSLocCode.Text, TxtSIssueNo.Text, "Get", DTP1.Text, DTP2.Text,TxtSItemCode.Text);
            if (Filldt.Rows.Count > 0)
            {
                FlxSFIProduct.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSFIProduct);
            }
            else
            {
                FlxSFIProduct.DataSource = Filldt;
                FlxSFIProduct.Refresh();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.FinalProductIssue("", "", "ShowAll", "", "","");
            if (Filldt.Rows.Count > 0)
            {
                FlxSFIProduct.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSFIProduct);
            }
            else
            {
                FlxSFIProduct.DataSource = Filldt;
                FlxSFIProduct.Refresh();
            }
        }

        private void FlxSFIProduct_Click(object sender, EventArgs e)
        {
            if (FlxSFIProduct.MouseRow > 0)
            {
                int selectedRow = FlxSFIProduct.Row;
                if (FlxSFIProduct.RowSel > 0)
                {
                    if (FlxSFIProduct.ColSel == 4)
                    {
                        string sp = (Convert.ToString(FlxSFIProduct[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtIssueNo.Text = sps[0].Substring(2);
                        DataTable Count = new DataTable();
                        Count = BL.FinalProductIssue("", Convert.ToString(FlxSFIProduct[selectedRow, 1]), "Count", "", "", "");
                        //if (SW.ChkReverseData("This IssueNo", "Tbl_FinalInspHd ", "IssueNo", Convert.ToString(FlxSFIProduct[selectedRow, 1]), "", "", "FinalInspection"))
                        //{
                            StrAction = "Update";
                            BtnSubmit.Text = "&Update";
                            DisplayHeaderTable(Convert.ToString(FlxSFIProduct[selectedRow, 1]));
                            DisplayDtTable(Convert.ToString(FlxSFIProduct[selectedRow, 1]));
                            SW.SWFormButtonStatus(this, "Update");
                            tabControl1.SelectedTab = Add;
                            FlxSFIProduct.Col = 1;
                            if (Count.Rows.Count > 0)
                            {
                                if (Convert.ToDouble(Count.Rows[0]["Counts"]) > 0)
                                {
                                    BtnSubmit.Enabled = false;
                                }

                            }
                      //  }

                    }
                    else if (FlxSFIProduct.ColSel == 5)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        FlxSFIProduct.Col = 1;
                        if (SW.ChkReverseData("This IssueNo", "Tbl_FinalInspHd ", "IssueNo", Convert.ToString(FlxSFIProduct[selectedRow, 1]), "", "", "FinalInspection"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                //DeleteDtData = BL.SelectSupEnq("Delete", Convert.ToString(FlxSFIProduct[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");FinalProductIssue
                                DeleteDtData = BL.FinalProductIssue("", Convert.ToString(FlxSFIProduct[selectedRow, 1]), "Delete", "", "","");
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
                                FlxSFIProduct.Col = 1;

                            }
                        }
                    }
                }
            }
        }

        public void DisplayHeaderTable(String IssueNo)
        {
            DataTable dt = new DataTable();
            dt = BL.FinalProductIssue("", IssueNo, "SelectHd", "", "","");
            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["IssueDate"]) == "")
                {
                    DTP.Text = "";
                }
                else
                {
                    DTP.Text = (Convert.ToDateTime(dt.Rows[0]["IssueDate"]).ToString("dd/MM/yyyy"));
                }
                TxtRequestNo.Text = dt.Rows[0]["RequestNo"].ToString();
                if (Convert.ToString(dt.Rows[0]["RequestDate"]) == "")
                {
                    TxtRequestDate.Text = "";
                }
                else
                {
                    TxtRequestDate.Text = (Convert.ToDateTime(dt.Rows[0]["RequestDate"]).ToString("dd/MM/yyyy"));
                }
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtIssueBy.Text = dt.Rows[0]["IssueBy"].ToString();
                TxtReqBy.Text = dt.Rows[0]["RequestBy"].ToString();
                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
            }
        }

        public void DisplayDtTable(string IssueNo)
        {
            FlxFIProduct.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FinalProductIssue("", IssueNo, "SelectDt", "", "","");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxFIProduct.Rows.Add();
                    FlxFIProduct[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                    FlxFIProduct[i + 1, 2] = dt.Rows[i]["PartName"].ToString();
                    FlxFIProduct[i + 1, 3] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxFIProduct[i + 1, 4] = dt.Rows[i]["RequestQty"].ToString();
                    FlxFIProduct[i + 1, 5] = dt.Rows[i]["StockQty"].ToString();
                    FlxFIProduct[i + 1, 6] = dt.Rows[i]["IssueQty"].ToString();
                    FlxFIProduct[i + 1, 7] = dt.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxFIProduct);
            }
        }

        private void TxtRequestNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("RequestNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("RequestNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("RequestNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable1(string IssueNo)
        {
            FlxFIProduct.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.FinalProductIssue("", IssueNo, "SelectDt1", "", "","");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxFIProduct.Rows.Add();
                    FlxFIProduct[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                    FlxFIProduct[i + 1, 2] = dt.Rows[i]["PartName"].ToString();
                    FlxFIProduct[i + 1, 3] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxFIProduct[i + 1, 4] = dt.Rows[i]["RequestQty"].ToString();
                    FlxFIProduct[i + 1, 5] = dt.Rows[i]["StockQty"].ToString();
                }
                //FlxFIProduct.AutoSizeCols();
                SW.SWRowHeaderNocomp(FlxFIProduct);
            }
        }

        private void FlxFIProduct_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxFIProduct.Row;
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (FlxFIProduct.ColSel == 1)
                {
                    Callsearch("ReqItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlxFIProduct.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxFIProduct);
                    SW.SWRowHeaderNocomp(FlxFIProduct);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxFIProduct);
                SW.SWRowHeaderNocomp(FlxFIProduct);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxFIProduct, FlxFIProduct.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxFIProduct);
        }

        private void FlxFIProduct_KeyPress(object sender, KeyPressEventArgs e)
        {
            int selectedRows = FlxFIProduct.Row;
            if (FlxFIProduct.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ReqItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void TxtReqBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("RequestBy");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
            //        FrmV.Show(this);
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
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("RequestBy");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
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
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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

        private void TxtIssueBy_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("IssueBy");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtIssueBy_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("IssueBy");
            //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
            //            FrmV.Show(this);
            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtIssueBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        if (TxtLocationCode.Text != "")
            //        {
            //            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //            {
            //                Callsearch("IssueBy");
            //                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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

        private void FlxFIProduct_Click(object sender, EventArgs e)
        {
         
        }

        private void FlxFIProduct_Leave(object sender, EventArgs e)
        {
           
        }

        private void FlxFIProduct_LeaveCell(object sender, EventArgs e)
        {
            int Selectedrow = FlxFIProduct.Row;
            if (FlxFIProduct.ColSel == 6)
            {
                for (int i = 1; i <= FlxFIProduct.Rows.Count - 1; i++)
                {
                    Double Request = (Convert.ToDouble(FlxFIProduct[i, 4]));
                    Double Issue = (Convert.ToDouble(FlxFIProduct[i, 6]));
                    if (Issue > Request)
                    {
                        MessageBox.Show("Issue Qty should Not Greater Than Request Qty");
                        FlxFIProduct[Selectedrow, 6] = 0.00;
                        return;
                    }
                }

            }
        }

        private void FlxFIProduct_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ReqItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SIssueItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
                        Callsearch("SIssueItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
                        Callsearch("SIssueItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SIssueLocation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
                    Callsearch("SIssueLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
                    Callsearch("SIssueLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSIssueNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("SIssueNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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

        private void TxtSIssueNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SIssueNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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

        private void TxtSIssueNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SIssueNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmFinalProductIssue");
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
    }
}
