using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmProductionProcessCost : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
        String com;
        DataTable DtInsert = new DataTable();
        string Count = "";
        public FrmProductionProcessCost()
        {
            InitializeComponent();
        }

        private void FrmProductionProcessCost_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Production Process Cost");
            StrAction = "Save";
            DTP3.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP4.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Enabled = true;
            TxtLocationName.Enabled = false;
            TxtItemName.Enabled = false;
            TxtWorkOrderDate.Enabled = false;
            TxtAccYear.Enabled = false;
            //TxtMachineName.Enabled = false;
            TxtEntryNo.Enabled = false;
            SW.SWCntrlsClear(this);
            //SW.SWRowHeaderNocomp(FlxGrdProductionProcessCost);
            GrdFill();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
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

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtWorkOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("WorkOrder");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkOrderNo_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("WorkOrder");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtWorkOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("WorkOrder");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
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
                        SW.SWComSearch("ProductionProcessCostCallsearch", "LocationCode", "Location", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;

                    case "WorkOrder":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "WorkOrder", "WorkOrder", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtItemCode.Text, TxtCustomerCode.Text, "", "", "", "", "");
                        break;

                    case "ItemCode":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "ItemCode", "ItemCode", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtWorkOrderNo.Text, TxtCustomerCode.Text, "", "", "", "", "");
                        break;

                    case "CustomerCode":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "CustomerCode", "CustomerCode", MdlAuto.StrAccYear, TxtLocationCode.Text, TxtWorkOrderNo.Text, TxtItemCode.Text, "", "", "", "", "");
                        break;

                    case "GrdItemCode":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "GrdItemCode", "GrdItemCode", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;

                    case "SLocation":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "SLocationCode", "SLocation", MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;

                    case "SEntryNo":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "SEntryNo", "SEntryNo", MdlAuto.StrAccYear, TxtSLocationCode.Text, "", "", "", "", "", "", "");
                        break;

                    case "OperatorName":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "OperatorName", "OperatorName","", "", "", "", "", "", "", "", "");
                        break;

                    case "OperatorName1":
                        SW.SWComSearch("ProductionProcessCostCallsearch", "OperatorName", "OperatorName1", "", "", "", "", "", "", "", "", "");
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

                    case "ItemCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        TxtQty.Text = FrmViewNew.ListSubVar1;
                        break;


                    case "GrdItemCode":
                        int selectedRow = FlxGrdProductionProcessCost.Row;
                        FlxGrdProductionProcessCost[selectedRow, 1] = FrmViewNew.listvar;
                        FlxGrdProductionProcessCost[selectedRow, 2] = FrmViewNew.ListSubVar;
                        break;

                    case "WorkOrder":
                        TxtWorkOrderNo.Text = FrmViewNew.listvar;
                        TxtWorkOrderDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "SLocation":
                        TxtSLocationCode.Text = FrmViewNew.listvar;
                        TxtSLocationName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "CustomerCode":
                        TxtCustomerCode.Text = FrmViewNew.listvar;
                        TxtCustomerName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SEntryNo":
                        TxtSEntryNo.Text = FrmViewNew.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Production Process Cost");
            DtInsert.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxGrdProductionProcessCost.Rows.Count = 1;
            FlxGrdProductionProcessCost.Rows.Count = 2;
            GrdFill();
            BtnSubmit.Text = "&Submit";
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

                //if (SW.SWFlxGridValidate(FlxGrdProductionProcessCost))
                //{
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);

                    }
               // }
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
                com = "PC" + TxtEntryNo.Text + "/" + result + result1;
            }
            else
            {
                com = TxtEntryNo.Text;
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("Description", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Length", typeof(string)));
            DtData.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData.Columns.Add(new DataColumn("RMThick", typeof(string)));
            DtData.Columns.Add(new DataColumn("CoatingThick", typeof(string)));
            DtData.Columns.Add(new DataColumn("TOTALTHK", typeof(string)));
            DtData.Columns.Add(new DataColumn("SQMPlate", typeof(string)));
            DtData.Columns.Add(new DataColumn("WeightMS", typeof(string)));
            DtData.Columns.Add(new DataColumn("WeightHF", typeof(string)));
            DtData.Columns.Add(new DataColumn("WEIGHTMSHF", typeof(string)));
            DtData.Columns.Add(new DataColumn("WorkorderQuantity", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalWeightMS", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalWeightHF", typeof(string)));
            DtData.Columns.Add(new DataColumn("TOTALWEIGHTMSHF", typeof(string)));
            DtData.Columns.Add(new DataColumn("SQMTOTALQTY", typeof(string)));
            DtData.Columns.Add(new DataColumn("FOURMMLAYER", typeof(string)));
            DtData.Columns.Add(new DataColumn("TOTALPRODUCEDSQM", typeof(string)));
            DtData.Columns.Add(new DataColumn("COILSQM", typeof(string)));
            DtData.Columns.Add(new DataColumn("TOTALCOIL", typeof(string)));
            DtData.Columns.Add(new DataColumn("BOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardQty", typeof(string)));
            //DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < FlxGrdProductionProcessCost.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["Description"] = Convert.ToString(FlxGrdProductionProcessCost[i, 0]);
                DRow["ItemCode"] = Convert.ToString(FlxGrdProductionProcessCost[i, 1]);
                DRow["ItemName"] = Convert.ToString(FlxGrdProductionProcessCost[i, 2]);
                DRow["Length"] = Convert.ToString(FlxGrdProductionProcessCost[i, 3]);
                DRow["Width"] = Convert.ToString(FlxGrdProductionProcessCost[i, 4]);
                DRow["RMThick"] = Convert.ToString(FlxGrdProductionProcessCost[i, 5]);
                DRow["CoatingThick"] = Convert.ToString(FlxGrdProductionProcessCost[i, 6]);
                DRow["TOTALTHK"] = Convert.ToString(FlxGrdProductionProcessCost[i, 7]);
                DRow["SQMPlate"] = Convert.ToString(FlxGrdProductionProcessCost[i, 8]);
                DRow["WeightMS"] = Convert.ToString(FlxGrdProductionProcessCost[i, 9]);
                DRow["WeightHF"] = Convert.ToString(FlxGrdProductionProcessCost[i, 10]);
                DRow["WEIGHTMSHF"] = Convert.ToString(FlxGrdProductionProcessCost[i, 11]);
                DRow["WorkorderQuantity"] = Convert.ToString(FlxGrdProductionProcessCost[i, 12]);
                DRow["TotalWeightMS"] = Convert.ToString(FlxGrdProductionProcessCost[i, 13]);
                DRow["TotalWeightHF"] = Convert.ToString(FlxGrdProductionProcessCost[i, 14]);
                DRow["TOTALWEIGHTMSHF"] = Convert.ToString(FlxGrdProductionProcessCost[i, 15]);
                DRow["SQMTOTALQTY"] = Convert.ToString(FlxGrdProductionProcessCost[i, 16]);
                DRow["FOURMMLAYER"] = Convert.ToString(FlxGrdProductionProcessCost[i, 17]);
                DRow["TOTALPRODUCEDSQM"] = Convert.ToString(FlxGrdProductionProcessCost[i, 18]);
                DRow["COILSQM"] = Convert.ToString(FlxGrdProductionProcessCost[i, 19]);
                DRow["TOTALCOIL"] = Convert.ToString(FlxGrdProductionProcessCost[i, 20]);
                DRow["BOM"] = Convert.ToString(FlxGrdProductionProcessCost[i, 21]);
                DRow["JobCardQty"] = Convert.ToString(FlxGrdProductionProcessCost[i, 22]);
                //DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DataTable DtInsert = new DataTable();
            DtInsert = BL.ProductionProcessCost(TxtLocationCode.Text, com, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtAccYear.Text, TxtWorkOrderNo.Text, TxtItemCode.Text,TxtItemName.Text,
                TxtCustomerCode.Text, TxtQty.Text, TxtUPH.Text, DTP1.Text, "", "", "", IncNo, MdlAuto.StrUserName, SW.SWDateNow(), FlagType, DtAllocate, "", "");
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            DtData.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxGrdProductionProcessCost.Rows.Count = 1;
            FlxGrdProductionProcessCost.Rows.Count = 2;
            GrdFill();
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
                        IncNo = SW.SWGetMaxCode("Tbl_PrdProcessCostHd", "IncNo", "", "AccYear", TxtAccYear.Text, "");
                        TxtEntryNo.Text = "PC" + Convert.ToString(string.Format("{0:D5}", IncNo)) + "/" + result + result1;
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

  

    
        private void FlxGrdProductionProcessCost_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            int selectedRows = FlxGrdProductionProcessCost.Row;
            if (FlxGrdProductionProcessCost[selectedRows, 3] != "" && FlxGrdProductionProcessCost[selectedRows, 4] != "" && FlxGrdProductionProcessCost[selectedRows, 5] != "") //&& FlxGrdProductionProcessCost[selectedRows, 5] != "")
            {
                Double CoatingThick = 0.00,TOTALTHK = 0.00, SQMPlate = 0.00, WeightMS = 0.00, WeightHF = 0.00, WEIGHTMSHF = 0.00, WorkorderQuantity = 0.00, TotalWeightMS = 0.00, TotalWeightHF = 0.00,
                    TOTALWEIGHTMSHF = 0.00, SQMTOTALQTY = 0.00,FOURMMLAYER = 0.00,TOTALPRODUCEDSQM = 0.00,COILSQM = 0.00,TOTALCOIL = 0.00,BOM=0.00,JobCardQty=0.00;

                Double Length = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 3]);
                Double Width = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 4]);
                Double RMThick = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 5]);
                CoatingThick = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 6]);

                TOTALTHK = RMThick + CoatingThick;
                SQMPlate = (Length / 1000) * (Width / 1000);
                WeightMS = SQMPlate * 7.86 * RMThick;
                WeightHF = SQMPlate * CoatingThick * 6.8;
                WEIGHTMSHF = SQMPlate * 7.34 * TOTALTHK;
                //WorkorderQuantity = Convert.ToDouble(TxtQty.Text);
                //WorkorderQuantity = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 11]);
                if (Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 12]) != 0.00)
                {
                    WorkorderQuantity = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 12]);
                }
                else
                {
                    WorkorderQuantity = 0.00;
                }
                TotalWeightMS = WorkorderQuantity * WeightMS;
                TotalWeightHF = WeightHF * WorkorderQuantity;
                TOTALWEIGHTMSHF = WEIGHTMSHF * WorkorderQuantity;
                SQMTOTALQTY = WorkorderQuantity * SQMPlate;
                FOURMMLAYER = Convert.ToDouble(FlxGrdProductionProcessCost[selectedRows, 16]);
                TOTALPRODUCEDSQM = SQMTOTALQTY * FOURMMLAYER;
                COILSQM = CoatingThick * 7;
                TOTALCOIL = SQMTOTALQTY * COILSQM;

                FlxGrdProductionProcessCost[selectedRows, 7] = Math.Round(TOTALTHK,2);
                FlxGrdProductionProcessCost[selectedRows, 8] = Math.Round(SQMPlate,2);
                FlxGrdProductionProcessCost[selectedRows, 9] = Math.Round(WeightMS,2);
                FlxGrdProductionProcessCost[selectedRows, 10] = Math.Round(WeightHF,2);
                FlxGrdProductionProcessCost[selectedRows, 11] = Math.Round(WEIGHTMSHF,2);
                FlxGrdProductionProcessCost[selectedRows, 12] = Math.Round(WorkorderQuantity,2);
                FlxGrdProductionProcessCost[selectedRows, 13] = Math.Round(TotalWeightMS,2);
                FlxGrdProductionProcessCost[selectedRows, 14] = Math.Round(TotalWeightHF,2);
                FlxGrdProductionProcessCost[selectedRows, 15] = Math.Round(TOTALWEIGHTMSHF,2);
                FlxGrdProductionProcessCost[selectedRows, 16] = Math.Round(SQMTOTALQTY,2);
                FlxGrdProductionProcessCost[selectedRows, 18] = Math.Round(TOTALPRODUCEDSQM,2);
                FlxGrdProductionProcessCost[selectedRows, 19] = Math.Round(COILSQM,2);
                FlxGrdProductionProcessCost[selectedRows, 20] = Math.Round(TOTALCOIL,2);

                if (selectedRows == 1)
                {
                    FlxGrdProductionProcessCost[selectedRows, 10] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 11] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 14] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 15] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 17] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 18] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 19] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 20] = 0.00;
                    BOM = TotalWeightMS / WorkorderQuantity;
                    FlxGrdProductionProcessCost[selectedRows, 21] = Math.Round(BOM, 2);
                    FlxGrdProductionProcessCost[selectedRows, 22] = Math.Round(TotalWeightMS, 2);
                }
                else if (selectedRows == 2)
                {
                    FlxGrdProductionProcessCost[selectedRows, 17] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 18] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 19] = 0.00;
                    FlxGrdProductionProcessCost[selectedRows, 20] = 0.00;
                }
                else if (selectedRows == 3)
                {
                    BOM = TOTALCOIL / WorkorderQuantity;
                    FlxGrdProductionProcessCost[selectedRows, 21] = Math.Round(BOM, 2);
                    FlxGrdProductionProcessCost[selectedRows, 22] = Math.Round(TOTALCOIL, 2);
                }
            }
        }

        private void FlxGrdProductionProcessCost_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlxGrdProductionProcessCost.Row;
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                if (FlxGrdProductionProcessCost.ColSel == 1)
                {
                    //if (Convert.ToString(FlxGrdProductionProcessCost[2, 1]) != "")
                    //{
                        Callsearch("GrdItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.ShowDialog(this);
                   // }
                }
            }
        }

        private void FlxGrdProductionProcessCost_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location Code Should Not Be Empty");
                return;
            }
            if (TxtWorkOrderNo.Text == "")
            {
                MessageBox.Show("WorkOrderNo Should Not Be Empty");
                return;
            }
            if (TxtItemCode.Text == "")
            {
                MessageBox.Show("ItemCode Should Not Be Empty");
                return;
            }
            if (TxtCustomerCode.Text == "")
            {
                MessageBox.Show("CustomerCode Should Not Be Empty");
                return;
            }
            if (TxtUPH.Text == "")
            {
                MessageBox.Show("UPH Should Not Be Empty");
                return;
            }
            if (TxtUPH.Text == "")
            {
                MessageBox.Show("UPH Should Not Be Empty");
                return;
            }
        }

        private void TxtSLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                    FrmV.Show(this);
               // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    //{
                        Callsearch("SLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
               // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    if (TxtSLocationCode.Text != "")
                    {
                        Callsearch("SEntryNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    if (TxtSLocationCode.Text != "")
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SEntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
               // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    if (TxtSLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("SEntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlxGrdSProductionProcessCost.Rows.Count) > 1)
                {
                    SW.SWCntrlsClear(this);
                    FlxGrdProductionProcessCost.Rows.Count = 1;
                    FlxGrdProductionProcessCost.Rows.Count = 2;
                    DTP3.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTP4.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    TxtSLocationCode.Clear();
                    TxtLocationName.Clear();
                    TxtSEntryNo.Clear();
                    StrAction = "Save";
                    StrAction = "Cancel";
                }

                else
                {
                    SW.SWCntrlsClear(this);
                    FlxGrdProductionProcessCost.Rows.Count = 1;
                    FlxGrdProductionProcessCost.Rows.Count = 2;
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
            Filldt = BL.ProductionProcessCostDt(TxtSLocationCode.Text, TxtSEntryNo.Text, "Fill", DTP3.Text, DTP4.Text, "");
            if (Filldt.Rows.Count > 0)
            {
                FlxGrdSProductionProcessCost.DataSource = Filldt;
                //SW.SWRowHeaderNocomp(FlxGrdSProductionProcessCost);
            }
            else
            {
                FlxGrdSProductionProcessCost.DataSource = Filldt;
                FlxGrdSProductionProcessCost.Refresh();
            }
        }

        private void FlxGrdSProductionProcessCost_Click(object sender, EventArgs e)
        {
            if (FlxGrdSProductionProcessCost.MouseRow > 0)
            {
                int selectedRow = FlxGrdSProductionProcessCost.Row;
                if (FlxGrdSProductionProcessCost.RowSel > 0)
                {
                    if (FlxGrdSProductionProcessCost.ColSel == 4)
                    {
                        string sp = (Convert.ToString(FlxGrdSProductionProcessCost[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntryNo.Text = sps[0].Substring(2);
                        DataTable count = new DataTable();
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(FlxGrdSProductionProcessCost[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(FlxGrdSProductionProcessCost[selectedRow, 1]));
                        GrdFill();
                        SW.SWFormButtonStatus(this, "Update");
                        tabControl1.SelectedTab = Add;
                        FlxGrdSProductionProcessCost.Col = 1;

                    }
                    else if (FlxGrdSProductionProcessCost.ColSel == 5)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        FlxGrdSProductionProcessCost.Col = 1;
                        //if (SW.ChkReverseData("This Request", "Tbl_FIProduct ", "RequestNo", Convert.ToString(FlxGrdSProductionProcessCost[selectedRow, 1]), "", "", "Final Product Issue"))
                        //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                //DeleteDtData = BL.SelectSupEnq("Delete", Convert.ToString(FlxGrdSProductionProcessCost[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");
                                DeleteDtData = BL.ProductionProcessCostDt("", Convert.ToString(FlxGrdSProductionProcessCost[selectedRow, 1]), "Delete", "", "", "");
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
                                FlxGrdSProductionProcessCost.Col = 1;

                            }
                       // }
                    }
                }
            }
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataTable dt = new DataTable();
            dt = BL.ProductionProcessCostDt("", EntryNo, "SelectHd", "", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                TxtWorkOrderNo.Text = dt.Rows[0]["WorkOrderNo"].ToString();
                TxtWorkOrderDate.Text = Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", TxtWorkOrderNo.Text)).ToString("dd/MM/yyyy");
                TxtItemCode.Text = dt.Rows[0]["ItemCode"].ToString();
                TxtItemName.Text = dt.Rows[0]["ItemName"].ToString();
                //TxtMachineCode.Text = dt.Rows[0]["MachineCode"].ToString();
                //TxtMachineName.Text = SW.SWGet_Name("MachineName", "Tbl_MachineHd", "MachineCode", TxtMachineCode.Text);
                //CmbShift.Text = dt.Rows[0]["Shift"].ToString();
                TxtUPH.Text = dt.Rows[0]["UPH"].ToString();
                TxtCustomerCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustomerCode.Text);
                TxtQty.Text = dt.Rows[0]["Qty"].ToString();
                if (Convert.ToString(dt.Rows[0]["JobCardDate"]) == "")
                {
                    DTP1.Text = "";
                }
                else
                {
                    DTP1.Text = (Convert.ToDateTime(dt.Rows[0]["JobCardDate"]).ToString("dd/MM/yyyy"));
                }
               // TxtStartTime.Text = dt.Rows[0]["StartTime"].ToString();
                //if (Convert.ToString(dt.Rows[0]["EndDate"]) == "")
                //{
                //    DTP1.Text = "";
                //}
                //else
                //{
                //    DTP1.Text = (Convert.ToDateTime(dt.Rows[0]["EndDate"]).ToString("dd/MM/yyyy"));
                //}
                //TxtEndTime.Text = dt.Rows[0]["EndTime"].ToString();
                //TxtOperatorName.Text = dt.Rows[0]["OperatorName"].ToString();
            }
        }

        public void DisplayDtTable(string EntryNo)
        {
            FlxGrdProductionProcessCost.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.ProductionProcessCostDt("", EntryNo, "SelectDt", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxGrdProductionProcessCost.Rows.Add();
                    //FlxGrdProductionProcessCost[i + 1, 1] = dt.Rows[i]["Description"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 1] = dt.Rows[i]["ItemCode"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 2] = dt.Rows[i]["ItemName"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 3] = dt.Rows[i]["Length"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 4] = dt.Rows[i]["Width"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 5] = dt.Rows[i]["RMThick"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 6] = dt.Rows[i]["CoatingThick"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 7] = dt.Rows[i]["TOTALTHK"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 8] = dt.Rows[i]["SQMPlate"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 9] = dt.Rows[i]["WeightMS"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 10] = dt.Rows[i]["WeightHF"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 11] = dt.Rows[i]["WEIGHTMSHF"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 12] = dt.Rows[i]["WorkorderQuantity"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 13] = dt.Rows[i]["TotalWeightMS"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 14] = dt.Rows[i]["TotalWeightHF"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 15] = dt.Rows[i]["TOTALWEIGHTMSHF"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 16] = dt.Rows[i]["SQMTOTALQTY"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 17] = dt.Rows[i]["FOURMMLAYER"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 18] = dt.Rows[i]["TOTALPRODUCEDSQM"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 19] = dt.Rows[i]["COILSQM"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 20] = dt.Rows[i]["TOTALCOIL"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 21] = dt.Rows[i]["BOM"].ToString();
                    FlxGrdProductionProcessCost[i + 1, 22] = dt.Rows[i]["JobCardQty"].ToString();
                }
               // SW.SWRowHeaderNocomp(FlxGrdProductionProcessCost);
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.ProductionProcessCostDt(TxtSLocationCode.Text,TxtSEntryNo.Text, "Get", DTP3.Text, DTP4.Text, "");
            if (Filldt.Rows.Count > 0)
            {
                FlxGrdSProductionProcessCost.DataSource = Filldt;
                //SW.SWRowHeaderNocomp(FlxGrdSProductionProcessCost);
            }
            else
            {
                FlxGrdSProductionProcessCost.DataSource = Filldt;
                FlxGrdSProductionProcessCost.Refresh();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.ProductionProcessCostDt("", "", "ShowAll", "", "", "");
            if (Filldt.Rows.Count > 0)
            {
                FlxGrdSProductionProcessCost.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxGrdSProductionProcessCost);
            }
            else
            {
                FlxGrdSProductionProcessCost.DataSource = Filldt;
                FlxGrdSProductionProcessCost.Refresh();
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("CustomerCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("CustomerCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("CustomerCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFill()
        {
            FlxGrdProductionProcessCost.Rows.Count = 5;
            FlxGrdProductionProcessCost.Rows.Fixed = 1;
            FlxGrdProductionProcessCost.Cols.Fixed = 1;

            FlxGrdProductionProcessCost[0, 0] = "DESCRIPTION";
            FlxGrdProductionProcessCost[1, 0] = "INPUT PLATE";
            FlxGrdProductionProcessCost[2, 0] = "Shrinkage";
            FlxGrdProductionProcessCost[3, 0] = "INPUT FCW WIRE(Coated Area Only)";
            FlxGrdProductionProcessCost[4, 0] = "FINAL PART";
            //FlxGrdProductionProcessCost.AutoSizeCols();
        }

        private void FlxGrdProductionProcessCost_DoubleClick(object sender, EventArgs e)
        {
            if (FlxGrdProductionProcessCost.ColSel == 1)
            {
                int selectedRow = FlxGrdProductionProcessCost.Row;

                //if (Convert.ToString(FlxGrdProductionProcessCost[2, 1]) != "")
                //{
                    Callsearch("GrdItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmProductionProcessCost");
                    FrmV.ShowDialog(this);
               // }
            }
        }

        private void TxtEntryNo_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
