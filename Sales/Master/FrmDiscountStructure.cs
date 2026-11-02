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

namespace SWOT_MFG
{
    public partial class FrmDiscountStructure : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        int Incno;

        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow1, DRow2;


        public FrmDiscountStructure()
        {
            InitializeComponent();
            WaterMark();
        }

        private void FrmDiscountStructure_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");     

            DtData1.Columns.Add(new DataColumn("DiscountStructureNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("DiscountCode", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ACCESSORIES", typeof(int)));
            DtData1.Columns.Add(new DataColumn("GASSTOVE", typeof(int)));
            DtData1.Columns.Add(new DataColumn("PRESSURECOOKER", typeof(int)));
            DtData1.Columns.Add(new DataColumn("WETGRINDER", typeof(int)));
            DtData1.Columns.Add(new DataColumn("APPLICABLE", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Sino", typeof(int)));

            DtData2.Columns.Add(new DataColumn("DiscountStructureNo", typeof(String)));
            DtData2.Columns.Add(new DataColumn("DealerCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Applicable", typeof(int)));
            DtData2.Columns.Add(new DataColumn("Sino", typeof(int)));

            LoadColumnHeader();
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                TransDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = MdlAuto.StrAccYear;
                dt = BL.SelectDiscountStructure("",MdlAuto.StrAccYear,"","","", "CodeGen");
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["IncNo"] == DBNull.Value)
                    {
                        Incno = 1;
                    }
                    else
                    {
                        Incno = Convert.ToInt32(dt.Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                else
                {
                    Incno = 1;
                }
                TxtDisNo.Text = Convert.ToString(string.Format("{0:D5}", Incno));
            }
        }

        private void LoadColumnHeader()
        {
            DataTable DtState = new DataTable();
            TxtFromDt.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TransDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            DtState = BL.SelectDiscountStructure("", "", CmbState.Text, "", "", "StateList");
            if (DtState.Rows.Count > 0)
            {
                CmbState.Items.Clear();
                for (int a = 0; a < DtState.Rows.Count; a++)
                {
                    CmbState.Items.Add(DtState.Rows[a]["StateName"].ToString());
                }
            }
            CodeGen();
            FlxGrdDisCount.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            FlxGrdDisCount.Rows.Count = 1;
            FlxGrdDisCount.Cols.Count = 7;

            //Checkbox column
            Column checkboxCol = FlxGrdDisCount.Cols[2];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;
            Column checkboxCol1 = FlxGrdDisCount.Cols[3];
            checkboxCol1.DataType = typeof(Boolean);
            checkboxCol1.Width = 75;
            Column checkboxCol2 = FlxGrdDisCount.Cols[4];
            checkboxCol2.DataType = typeof(Boolean);
            checkboxCol2.Width = 75;
            Column checkboxCol3 = FlxGrdDisCount.Cols[5];
            checkboxCol3.DataType = typeof(Boolean);
            checkboxCol3.Width = 75;

            FlxGrdDisCount.Cols[6].Editor = c1ComboBox1;
            FlxGrdDisCount[0, 0] = "DISCOUNT CODE";
            FlxGrdDisCount[0, 1] = "DISCOUNT NAME";
            FlxGrdDisCount[0, 2] = "ACCESSORIES";
            FlxGrdDisCount[0, 3] = "GAS STOVE";
            FlxGrdDisCount[0, 4] = "PRESSURE COOKER";
            FlxGrdDisCount[0, 5] = "WET GRINDER";
            FlxGrdDisCount[0, 6] = "APPLICABLE";
            
            FlxGrdDealerList.Rows.Count = 1;
            FlxGrdDealerList.Cols.Count = 4;

            Column checkboxCol4 = FlxGrdDealerList.Cols[3];
            checkboxCol4.DataType = typeof(Boolean);
            checkboxCol4.Width = 75;

            FlxGrdDealerList[0, 0] = "DEALER CODE";
            FlxGrdDealerList[0, 1] = "DEALER NAME";
            FlxGrdDealerList[0, 2] = "AREA NAME";
            FlxGrdDealerList[0, 3] = "APPLICABLE";

            FlxGrdDisCount.Cols[0].Width = 120;
            FlxGrdDisCount.Cols[1].Width = 200;
            FlxGrdDisCount.Cols[2].Width = 170;
            FlxGrdDisCount.Cols[3].Width = 170;
            FlxGrdDisCount.Cols[4].Width = 170;
            FlxGrdDisCount.Cols[5].Width = 170;
            FlxGrdDisCount.Cols[6].Width = 170;

            FlxGrdDealerList.Cols[0].Width = 150;
            FlxGrdDealerList.Cols[1].Width = 350;
            FlxGrdDealerList.Cols[2].Width = 300;
            FlxGrdDealerList.Cols[3].Width = 170;
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "Discount":
                    SW.SWComSearch("SELECT DiscountCode,DiscountName,percentage,DiscountType FROM Tbl_DiscountMaster", "Discount", "DiscountCode", "DiscountName", this, "", "Discount Code", "Discount Name", "Asc", "percentage", "Percentage", "DiscountType", "Discount Type", "", "", "", "", "", "", "", 0, "");
                    break;

                case "DiscountStructure":
                    SW.SWComSearch("SELECT DiscountStructureNo,TransDate,DisState FROM Tbl_DiscountStructureHt", "DiscountStructure", "DiscountStructureNo", "TransDate", this, "", "Discount Structure No", "Discount Trans.Dt", "Asc", "DisState", "State", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Discount":
                    int RowCount = FlxGrdDisCount.Rows.Count;
                    if ((FlxGrdDisCount.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReaptedTwo(FlxGrdDisCount, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            RowCount = FlxGrdDisCount.Rows.Count;
                            FlxGrdDisCount[RowCount - 1, 0] = FrmView.listvar;
                            FlxGrdDisCount[RowCount - 1, 1] = FrmView.ListSubVar;
                            FlxGrdDisCount.Rows.Add();
                        }
                        else
                        {
                            MessageBox.Show("This Discount Code Already Exist", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        int selectedRow = FlxGrdDisCount.Row;
                        if (SW.SWFlexGridCheckReaptedTwo(FlxGrdDisCount, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            FlxGrdDisCount[selectedRow, 0] = FrmView.listvar;
                            FlxGrdDisCount[selectedRow, 1] = FrmView.ListSubVar;
                            FlxGrdDisCount.Rows.Add();
                        }
                        else
                        {
                            MessageBox.Show("This Discount Code Already Exist", SW.strCompanyName);
                        }
                    }
                    break;

                case "DiscountStructure":
                    TxtSDisNo.Text = FrmView.listvar;
                    break;
            }
        }

        private void FlxGrdDisCount_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdDisCount.ColSel == 0)
            {
                Callsearch("Discount");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountStructure");
                FrmV.ShowDialog(this);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable DtDealer = new DataTable();
            DtDealer = BL.SelectDiscountStructure("", "", CmbState.Text, "", "", "DealerList");
            if (DtDealer.Rows.Count > 0)
            {
                for (int i = 0; i < DtDealer.Rows.Count; i++)
                {
                    FlxGrdDealerList.Rows.Add();
                    FlxGrdDealerList[FlxGrdDealerList.Rows.Count - 1, 0] = DtDealer.Rows[i]["CustomerCode"].ToString();
                    FlxGrdDealerList[FlxGrdDealerList.Rows.Count - 1, 1] = DtDealer.Rows[i]["CustomerName"].ToString();
                    FlxGrdDealerList[FlxGrdDealerList.Rows.Count - 1, 2] = DtDealer.Rows[i]["AreaName"].ToString();
                }
            }
            FlxGrdDisCount.Rows.Count = 2;
        }

        private void FlxGrdDisCount_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdDisCount.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdDisCount, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlxGrdDisCount.ColSel == 0)
                {
                    Callsearch("Discount");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountStructure");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                SW.C1RowDelete(FlxGrdDisCount);
            }
            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdDisCount);
                FlxGrdDisCount.Rows.Remove(FlxGrdDisCount.RowSel);
            }
        }

        private void ChangeRecord(String StrAction)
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

        private void InsertTable(String Type)
        {
            DataTable DtInsert = new DataTable();
            int Acc, GS, PC, WG = 0;
            if (StrAction == "Save")
            {
                CodeGen();
            }
            string com = Convert.ToString(TxtDisNo.Text + "/" + TxtAccYear.Text);
            for (int i = 1; i < FlxGrdDisCount.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["DiscountStructureNo"] = Convert.ToString(com);
                DRow1["DiscountCode"] = Convert.ToString(FlxGrdDisCount[i, 0]);
                if (Convert.ToBoolean(FlxGrdDisCount[i, 2]) == true)
                {
                    Acc = 1;
                }
                else
                {
                    Acc = 0;
                }
                if (Convert.ToBoolean(FlxGrdDisCount[i, 3]) == true)
                {
                    GS = 1;
                }
                else
                {
                    GS = 0;
                }
                if (Convert.ToBoolean(FlxGrdDisCount[i, 4]) == true)
                {
                    PC = 1;
                }
                else
                {
                    PC = 0;
                }
                if (Convert.ToBoolean(FlxGrdDisCount[i, 5]) == true)
                {
                    WG = 1;
                }
                else
                {
                    WG = 0;
                }
                DRow1["ACCESSORIES"] = Acc;
                DRow1["GASSTOVE"] = GS;
                DRow1["PRESSURECOOKER"] = PC;
                DRow1["WETGRINDER"] = WG;
                DRow1["APPLICABLE"] = Convert.ToString(FlxGrdDisCount[i, 6]);
                DRow1["Sino"] = Convert.ToInt32(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
            
            for (int i = 1; i < FlxGrdDealerList.Rows.Count - 1; i++)
            {
                int Applicable = 0;
                if (Convert.ToBoolean(FlxGrdDealerList[i, 3]) == true)
                {
                    Applicable = 1;
                    DRow2 = DtData2.NewRow();
                    DRow2["DiscountStructureNo"] = Convert.ToString(com);
                    DRow2["DealerCode"] = Convert.ToString(FlxGrdDealerList[i, 0]);                 
                    DRow2["Applicable"] = Applicable;
                    DRow2["Sino"] = Convert.ToInt32(i);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
            }
            DtInsert = BL.DiscountStructureInsert(com.ToString(), TransDt.Text, CmbState.Text, DtAllocate1, DtAllocate2, MdlAuto.StrUserName, SW.SWDateNow().ToString("dd/MM/yyyy"),
                TxtDisNo.Text, MdlAuto.StrAccYear, Type,TxtFromDt.Text,TxtToDt.Text);

             ErrorResult = BL.checkErrorinDatatable(DtInsert);
             if (ErrorResult == "No Error" || ErrorResult == "No Records")
             {
                 MessageBox.Show("Dis.Structure No" + " " + Convert.ToString(com) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                 SW.SWCntrlsClear(this);
                 CmbState.SelectedIndex = -1;
                 StrAction = "Save";
                 SW.SWFormButtonStatus(this, "Save");
                 BtnSubmit.Text = "&Submit";
                 BtnProcess.Enabled = true;
                 LoadColumnHeader();
             }
             else
             {
                 MessageBox.Show("Error Result :" + ErrorResult.ToString());
             }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            if (TransDt.Text == "") // Reg As Such Sales Based
            {
                MessageBox.Show("Trans. Date should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TransDt.Focus();
                return;
            }
            if (TxtDisNo.Text == "") // Reg As Such Sales Based
            {
                MessageBox.Show("Dis.Structure No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtDisNo.Focus();
            }
            else
            {
                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                BtnProcess.Enabled = true;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                LoadColumnHeader();
                CodeGen();
            }
        }

        private void FillGrid()
        {
            FlxGrdDiscountEdit.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (!String.IsNullOrEmpty(TxtSDisNo.Text) && (TxtSDisNo.Text != "Press F1 For Help"))
            {
                dt = BL.SelectDiscountStructure(TxtSDisNo.Text, MdlAuto.StrAccYear, "", "", "", "SelectHt");
            }
            else
            {
                dt = BL.SelectDiscountStructure("", MdlAuto.StrAccYear, "", "", "", "FillGrid");
            }
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxGrdDiscountEdit.Rows.Add();
                    FlxGrdDiscountEdit[FlxGrdDiscountEdit.Rows.Count - 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                    FlxGrdDiscountEdit[FlxGrdDiscountEdit.Rows.Count - 1, 1] = dt.Rows[i]["DiscountStructureNo"].ToString();
                    FlxGrdDiscountEdit[FlxGrdDiscountEdit.Rows.Count - 1, 2] = Convert.ToDateTime(dt.Rows[i]["TransDate"]).ToString("dd/MM/yyyy");
                    FlxGrdDiscountEdit[FlxGrdDiscountEdit.Rows.Count - 1, 3] = dt.Rows[i]["DisState"].ToString();
                    FlxGrdDiscountEdit[FlxGrdDiscountEdit.Rows.Count - 1, 4] = Convert.ToDateTime(dt.Rows[i]["FromDt"]).ToString("dd/MM/yyyy");
                    FlxGrdDiscountEdit[FlxGrdDiscountEdit.Rows.Count - 1, 5] = Convert.ToDateTime(dt.Rows[i]["ToDt"]).ToString("dd/MM/yyyy");
                }
            }
            SW.SWRowHeaderNocomp(FlxGrdDiscountEdit);
        }

        private void FrmDiscountStructure_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayHeaderTable(String DisStructureNo)
        {
            FlxGrdDisCount.Rows.Count = 1;
            DataTable DtHead = new DataTable();
            DtHead = BL.SelectDiscountStructure(DisStructureNo, "", "", "", "", "SelectDiscount");
            if (DtHead.Rows.Count > 0)
            {
                for (int j = 0; j < DtHead.Rows.Count; j++)
                {
                    FlxGrdDisCount.Rows.Add();
                    FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 0] = DtHead.Rows[j]["DiscountCode"].ToString();
                    FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 1] = DtHead.Rows[j]["DiscountName"].ToString();
                    if (DtHead.Rows[j]["ACCESSORIES"].ToString() == "1")
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 2] = true;
                    }
                    else
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 2] = false;
                    }
                    if (DtHead.Rows[j]["GASSTOVE"].ToString() == "1")
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 3] = true;
                    }
                    else
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 3] = false;
                    }
                    if (DtHead.Rows[j]["PRESSURECOOKER"].ToString() == "1")
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 4] = true;
                    }
                    else
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 4] = false;
                    }
                    if (DtHead.Rows[j]["WETGRINDER"].ToString() == "1")
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 5] = true;
                    }
                    else
                    {
                        FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 5] = false;
                    }
                    FlxGrdDisCount[FlxGrdDisCount.Rows.Count - 1, 6] = DtHead.Rows[j]["APPLICABLE"].ToString();
                }
                FlxGrdDisCount.Rows.Add();
            }
        }

        private void DisplayDtTable(String DisStructureNo)
        {
            FlxGrdDealerList.Rows.Count = 1;
            DataTable DtDealer = new DataTable();
            DtDealer = BL.SelectDiscountStructure(DisStructureNo, "", "", "", "", "SelectDealer");
            if (DtDealer.Rows.Count > 0)
            {
                for (int k = 0; k < DtDealer.Rows.Count; k++)
                {
                    FlxGrdDealerList.Rows.Add();
                    FlxGrdDealerList[FlxGrdDealerList.Rows.Count-1,0]=DtDealer.Rows[k]["DealerCode"].ToString();
                    FlxGrdDealerList[FlxGrdDealerList.Rows.Count-1,1]=DtDealer.Rows[k]["DealerName"].ToString();
                    FlxGrdDealerList[FlxGrdDealerList.Rows.Count-1,2]=DtDealer.Rows[k]["AreaName"].ToString();
                    if (DtDealer.Rows[k]["Applicable"].ToString() == "1")
                    {
                        FlxGrdDealerList[FlxGrdDealerList.Rows.Count-1,3]=true;
                    }
                    else
                    {
                        FlxGrdDealerList[FlxGrdDealerList.Rows.Count-1,3]=false;
                    }
                }
            }
        }

        private void FlxGrdDiscountEdit_Click(object sender, EventArgs e)
        {
            int CurrentRow = FlxGrdDiscountEdit.Row;
            int mouse = FlxGrdDiscountEdit.MouseRow;
            int mousecol = FlxGrdDiscountEdit.MouseCol;

            if (CurrentRow >= 1)
            {
                if (Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 1]) != "")
                {
                    if (FlxGrdDiscountEdit.ColSel == 7)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtDisNo.Text = sps[0].ToString();
                        TxtAccYear.Text = sps[1];
                        TransDt.Text = Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 2]);
                        CmbState.Text = Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 3]);
                        TxtFromDt.Text = Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 4]);
                        TxtToDt.Text = Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 5]);
                        DisplayHeaderTable(Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 1]));
                        DisplayDtTable(Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 1]));
                        BtnProcess.Enabled = false;
                        TbDiscount.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (FlxGrdDiscountEdit.ColSel == 8)
                    {
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.SelectDiscountStructure(Convert.ToString(FlxGrdDiscountEdit[CurrentRow, 1]), "", "", "", "", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FlxGrdDiscountEdit.Col = 1;
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSDisNo.Clear();
            WaterMark();
            FillGrid();
        }

        private void TbDiscount_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbDiscount.SelectedTab.Text == "Edit")
            {
                WaterMark();
                FillGrid();
            }
            else
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    BtnProcess.Enabled = true;
                    LoadColumnHeader();
                    CodeGen();
                }
            }
        }

        private void FlxGrdDisCount_SetupEditor(object sender, RowColEventArgs e)
        {
            FlxGrdDisCount.Cols[6].Editor = this.c1ComboBox1;
        }

        private void TxtFromDt_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtToDt_ValueChanged(object sender, EventArgs e)
        {

        }

        private void c1ComboBox1_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtFromDt_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtFromDt.Text != "")
                {
                    if (TxtFromDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtFromDt.Text);
                        TxtFromDt.Text = "";
                        TxtFromDt.Focus();
                    }
                    else
                    {
                        if (TxtToDt.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDt.Text), Convert.ToDateTime(TxtFromDt.Text), "To Date") == false)
                            {
                                TxtFromDt.Text = "";
                                TxtFromDt.Focus();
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

        private void TxtToDt_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtToDt.Text != "")
                {
                    if (TxtToDt.Text.Length < 10)
                    {
                        SW.IsDate(TxtToDt.Text);
                        TxtToDt.Text = "";
                        TxtToDt.Focus();
                    }
                    else
                    {
                        if (TxtToDt.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtToDt.Text), Convert.ToDateTime(TxtFromDt.Text), "To Date") == false)
                            {
                                TxtToDt.Text = "";
                                TxtToDt.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDisNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("DiscountStructure");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountStructure");
            FrmV.ShowDialog(this);
        }

        private void TxtSDisNo_Enter(object sender, EventArgs e)
        {
            if (TxtSDisNo.Text == "Press F1 For Help")
            {
                TxtSDisNo.Text = "";
                TxtSDisNo.ForeColor = Color.Black;
            }
        }

        private void TxtSDisNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("DiscountStructure");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountStructure");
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

        private void TxtSDisNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("DiscountStructure");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DiscountStructure");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtSDisNo_Leave(object sender, EventArgs e)
        {
            if (TxtSDisNo.Text.Length == 0)
            {
                TxtSDisNo.Text = "Press F1 For Help";
                TxtSDisNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSDisNo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void WaterMark()
        {
            TxtSDisNo.ForeColor = Color.Gray;
            TxtSDisNo.Text = "Press F1 For Help";
            this.TxtSDisNo.Leave += new System.EventHandler(this.TxtSDisNo_Leave);
            this.TxtSDisNo.Enter += new System.EventHandler(this.TxtSDisNo_Enter);
        }
    }
}
