using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;


namespace SWOT_MFG
{
    public partial class FrmOrderAcceptance : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc, TmpIncsch;
        DataTable dt = new DataTable();
        DataTable DS = new DataTable();
        DataTable DtAllocateUpload = new DataTable();
        DataTable DtDataUpload = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        String data = "0";
        String com;
        int IncNo;

        public FrmOrderAcceptance()
        {
            InitializeComponent();
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void ChkDespatch_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void textBox8_TextChanged(object sender, EventArgs e)
        {

        }

        private void DTP11_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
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
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.Show(this);
                    e.Handled = true;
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
                        Callsearch("WONO");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("WONO");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location Code Should Not Be Empty");
                        }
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
                        Callsearch("WONO");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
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
                        SW.SWComSearch("OrderAcceptanceCallsearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        break;

                    case "WONO":
                        SW.SWComSearch("OrderAcceptanceCallsearch", "WONO", "WONO", "", "", "", "", "", "", "", "", "");
                        break;

                    case "PartNo":
                        SW.SWComSearch("OrderAcceptanceCallsearch", "PartNo", "PartNo", TxtWorkOrderNo.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("OrderAcceptanceCallsearch", "ApprovedBy", "ApprovedBy", "", "", "", "", "", "", "", "", "");
                        break;

                    case "SLocation":
                        SW.SWComSearch("OrderAcceptanceCallsearch", "SLocation", "SLocation", "", "", "", "", "", "", "", "", "");
                        break;

                    case "SWONO":
                        SW.SWComSearch("OrderAcceptanceCallsearch", "SWONO", "SWONO", TxtSlocationCode.Text, TxtSOrderNo.Text, "", "", "", "", "", "", "");
                        break;

                    case "SOrder":
                        SW.SWComSearch("OrderAcceptanceCallsearch", "SOrder", "SOrder", TxtSlocationCode.Text, TxtSWorkOrderNo.Text, "", "", "", "", "", "", "");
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
                        break;

                    case "WONO":
                        TxtWorkOrderNo.Text = FrmViewNew.listvar;
                        TxtWorkOrderDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        TxtPurchaseOrderNo.Text = FrmViewNew.ListSubVar1;
                        TxtPurDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar2).ToString("dd/MM/yyyy");
                        String A = SW.SWGet_Name("Document", "Tbl_WoDoc", "WoNo", TxtWorkOrderNo.Text);
                        CmbDocmentation.Items.Add(A);
                        break;

                    case "ApprovedBy":
                       TxtApprovedBy.Text = FrmViewNew.listvar;
                       break;

                    case "SLocation":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtSLocationName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SWONO":
                        TxtSWorkOrderNo.Text = FrmViewNew.listvar;
                        TxtSWorkOrderDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "SOrder":
                        TxtSOrderNo.Text = FrmViewNew.listvar;
                        TxtSOrderDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                        break;

                    case "PartNo":
                        int RowCount = GridOrder.Rows.Count;
                        if ((GridOrder.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridOrder, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {
                                RowCount = GridOrder.Rows.Count;
                                GridOrder[RowCount - 1, 1] = FrmViewNew.listvar;
                                GridOrder[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                GridOrder[RowCount - 1, 3] = FrmViewNew.ListSubVar1;
                                GridOrder[RowCount - 1, 10] = FrmViewNew.ListSubVar2;
                                GridOrder[RowCount - 1, 11] = FrmViewNew.ListSubVar3;
                                GridOrder[RowCount - 1, 9] = FrmViewNew.ListSubVar4;
                            }

                            else
                            {
                                MessageBox.Show("ItemCode Already Exist", SW.strCompanyName);
                            }
                            //GridOrder.AutoSizeCols();
                            SW.SWRowHeaderNocomp(GridOrder);
                        }
                        else
                        {
                            int selectedRow = GridOrder.Row;
                            if (SW.SWFlexGridCheckReaptedTwo(GridOrder, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 2))
                            {

                                GridOrder[selectedRow, 1] = FrmViewNew.listvar;
                                GridOrder[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                GridOrder[selectedRow, 3] = FrmViewNew.ListSubVar1;
                                GridOrder[selectedRow, 10] = FrmViewNew.ListSubVar2;
                                GridOrder[selectedRow, 11] = FrmViewNew.ListSubVar3;
                                GridOrder[selectedRow, 9] = FrmViewNew.ListSubVar4;
                            }
                            else
                            {
                                MessageBox.Show("ItemCode Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(GridOrder);
                        }

                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmOrderAcceptance_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Order Acceptance");
            StrAction = "Save";
            DTP5.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP6.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Enabled = true;
            SW.SWCntrlsClear(this);
            CmbDocmentation.Items.Clear();
            TxtAccYear.Text = SW.AccountYear();
            TxtReqBy.Text = MdlAuto.StrUserName;
            CodeGen();
            TxtTWANo.Enabled = true;
            TXtPac.Enabled = true;
        }

        private void TxtSOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlocationCode.Text != "")
                {
                    Callsearch("SOrder");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                   
                        if (TxtSlocationCode.Text != "")
                        {
                            Callsearch("SOrder");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location Code Should Not Be Empty");
                        }
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                    if (TxtSlocationCode.Text != "")
                    {
                        Callsearch("SOrder");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWorkOrderNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSlocationCode.Text != "")
                {
                    Callsearch("SWONO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWorkOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    if (TxtSlocationCode.Text != "")
                    {
                        Callsearch("SWONO");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSWorkOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSlocationCode.Text != "")
                {
                    Callsearch("SWONO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Location Code Should Not Be Empty");
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    
                        Callsearch("SLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSlocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
               
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.Show(this);
                    e.Handled = true;
                
            }
            catch (Exception ex)
            {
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

                //if (SW.SWFlxGridValidate(GridOrder))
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

        private void 
            InsertTable(String FlagType)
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
                com = TxtOrderNo.Text + "/" + result + result1;
            }
            else
            {
                com = TxtOrderNo.Text;
            }
            DataRow DRow = null;
           
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("Dimension", typeof(string)));
            DtData.Columns.Add(new DataColumn("Coating", typeof(string)));
            DtData.Columns.Add(new DataColumn("BaseThk", typeof(string)));
            DtData.Columns.Add(new DataColumn("Base", typeof(string)));
            DtData.Columns.Add(new DataColumn("Bend", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("DrawingRefNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Product", typeof(string)));
            DtData.Columns.Add(new DataColumn("WearFactor", typeof(string)));
            DtData.Columns.Add(new DataColumn("Chromium", typeof(string)));
            DtData.Columns.Add(new DataColumn("Carbon", typeof(string)));
            DtData.Columns.Add(new DataColumn("OtherKeyElement", typeof(string)));
            DtData.Columns.Add(new DataColumn("HardNessRockWell", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 1; i < GridOrder.Rows.Count; i++)
            {
                DRow = DtData.NewRow();
                DRow["PartNo"] = Convert.ToString(GridOrder[i, 1]);
                DRow["PartName"] = Convert.ToString(GridOrder[i, 2]);
                DRow["JobDescription"] = Convert.ToString(GridOrder[i, 3]);
                DRow["Dimension"] = Convert.ToString(GridOrder[i, 4]);
                DRow["Coating"] = Convert.ToString(GridOrder[i, 5]);
                DRow["BaseThk"] = Convert.ToString(GridOrder[i, 6]);
                DRow["Base"] = Convert.ToString(GridOrder[i, 7]);
                DRow["Bend"] = Convert.ToString(GridOrder[i, 8]);
                DRow["Qty"] = Convert.ToString(GridOrder[i, 9]);
                DRow["DrawingRefNo"] = Convert.ToString(GridOrder[i, 10]);
                DRow["Product"] = Convert.ToString(GridOrder[i, 11]);
                DRow["WearFactor"] = Convert.ToString(GridOrder[i, 12]);
                DRow["Chromium"] = Convert.ToString(GridOrder[i, 13]);
                DRow["Carbon"] = Convert.ToString(GridOrder[i, 14]);
                DRow["OtherKeyElement"] = Convert.ToString(GridOrder[i, 15]);
                DRow["HardNessRockWell"] = Convert.ToString(GridOrder[i, 16]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String Fabrication;
            if (ChkFabrication.Checked == true)
            {
                Fabrication = "1";
            }
            else
            {
                Fabrication = "0";
            }
          
            String Despatch;
            if (ChkDespatch.Checked == true)
            {
                Despatch = "1";
            }
            else
            {
                Despatch = "0";
            }
           

            DataTable DtInsert = new DataTable();
           
            DtInsert = BL.OrderAcceptance(com, Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"),TxtAccYear.Text,TxtLocationCode.Text,TxtWorkOrderNo.Text,TxtWorkOrderDate.Text,TxtPurchaseOrderNo.Text,TxtPurDate.Text,TxtTWANo.Text,
                TxtTWADate.Text,TxtFromDt.Text,TxtToDt.Text,TxtExpDate.Text,CmbInsp.Text,CmbdrwAp.Text,CmbFreight.Text,CmbDelivery.Text,CmbDocmentation.Text,TxtPaymentTerms.Text,
                TXtPac.Text, Fabrication, Despatch, TxtReqBy.Text, TxtApprovedBy.Text, IncNo, MdlAuto.StrUserName, SW.SWDateNow(), FlagType, DtAllocate);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            DtData.Rows.Clear();
            DtData1.Rows.Clear();
            SW.SWCntrlsClear(this);
            CmbDocmentation.Items.Clear();
            TxtTWANo.Enabled = true;
            TXtPac.Enabled = true;
            GridOrder.Rows.Count = 1;
            GridOrder.Rows.Count = 2;
        }

        private void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    string result = TxtAccYear.Text.Substring(2, 3);
                    string result1 = TxtAccYear.Text.Substring(7, 2);
                    IncNo = SW.SWGetMaxCode("Tbl_OrderAcceptance", "IncNo","", "AccYear", TxtAccYear.Text, "");
                    TxtOrderNo.Text = "OAE" + Convert.ToString(string.Format("{0:D5}", IncNo)) + "/" + result + result1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridOrder_DoubleClick(object sender, EventArgs e)
        {
            if (GridOrder.ColSel == 2)
            {
                if (TxtLocationCode.Text != "")
                {
                    Callsearch("PartNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Should Not Be Empty");
                }
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Order Acceptance");
            StrAction = "Save";
            DTP5.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP6.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Enabled = true;
            SW.SWCntrlsClear(this);
            CmbDocmentation.Items.Clear();
            TxtAccYear.Text = SW.AccountYear();
            CodeGen();
            TxtTWANo.Enabled = true;
            TXtPac.Enabled = true;
            StrAction = "Save";
            BtnSubmit.Text = "&Submit";
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlxSOrder.Rows.Count) > 1)
                {
                    SW.SWCntrlsClear(this);
                    GridOrder.Rows.Count = 1;
                    GridOrder.Rows.Count = 2;
                    DTP5.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    DTP6.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    TxtSOrderNo.Clear();
                    TxtSOrderDate.Clear();
                    TxtSWorkOrderNo.Clear();
                    TxtSWorkOrderDate.Clear();
                    StrAction = "Save";
                    StrAction = "Cancel";
                }

                else
                {
                    SW.SWCntrlsClear(this);
                    GridOrder.Rows.Count = 1;
                    GridOrder.Rows.Count = 2;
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
                    CodeGen();
                }
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.OrderAcceptance1(TxtSlocationCode.Text,TxtSOrderNo.Text, TxtSWorkOrderNo.Text, "Fill", DTP5.Text, DTP6.Text);
            if (Filldt.Rows.Count > 0)
            {
                FlxSOrder.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSOrder);
            }
            else
            {
                FlxSOrder.DataSource = Filldt;
                FlxSOrder.Refresh();
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.OrderAcceptance1(TxtSlocationCode.Text, TxtSOrderNo.Text, TxtSWorkOrderNo.Text, "Get", DTP5.Text, DTP6.Text);
            if (Filldt.Rows.Count > 0)
            {
                FlxSOrder.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSOrder);
            }
            else
            {
                FlxSOrder.DataSource = Filldt;
                FlxSOrder.Refresh();
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.OrderAcceptance1("","", "", "ShowAll", "", "");
            if (Filldt.Rows.Count > 0)
            {
                FlxSOrder.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlxSOrder);
            }
            else
            {
                FlxSOrder.DataSource = Filldt;
                FlxSOrder.Refresh();
            }
        }

        private void FlxSOrder_Click(object sender, EventArgs e)
        {
            if (FlxSOrder.MouseRow > 0)
            {
                int selectedRow = FlxSOrder.Row;
                if (FlxSOrder.RowSel > 0)
                {
                    if (FlxSOrder.ColSel == 4)
                    {
                        string sp = (Convert.ToString(FlxSOrder[selectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtOrderNo.Text = sps[0];
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(FlxSOrder[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(FlxSOrder[selectedRow, 1]));
                        SW.SWFormButtonStatus(this, "Update");
                        tabControl1.SelectedTab = Add;
                        FlxSOrder.Col = 1;
                    }
                    else if (FlxSOrder.ColSel == 5)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        FlxSOrder.Col = 1;
                        //if (SW.ChkReverseData("This Request", "Tbl_FIProduct ", "RequestNo", Convert.ToString(FlxSOrder[selectedRow, 1]), "", "", "Final Product Issue"))
                        //{
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            //DeleteDtData = BL.SelectSupEnq("Delete", Convert.ToString(FlxSOrder[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");
                            DeleteDtData = BL.OrderAcceptance1("","", Convert.ToString(FlxSOrder[selectedRow, 1]), "Delete", "", "");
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
                            FlxSOrder.Col = 1;

                        }
                        //}
                    }
                }
            }
        }

        public void DisplayHeaderTable(String RequestNo)
        {
            DataTable dt = new DataTable();
            dt = BL.OrderAcceptance1("",RequestNo, "", "SelectHd", "", "");
            if (dt.Rows.Count > 0)
            {
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtWorkOrderNo.Text = dt.Rows[0]["WorkOrderNo"].ToString();
                if (Convert.ToString(dt.Rows[0]["WorkOrderDate"]) == "")
                {
                    TxtWorkOrderDate.Text = "";
                }
                else
                {
                    TxtWorkOrderDate.Text = Convert.ToDateTime(dt.Rows[0]["WorkOrderDate"]).ToString("dd/MM/yyyy");
                }
                TxtPurchaseOrderNo.Text = dt.Rows[0]["PurchaseOrderNo"].ToString();
                if (Convert.ToString(dt.Rows[0]["PurchaseOrderDate"]) == "")
                {
                    TxtPurDate.Text = "";
                }
                else
                {
                    TxtPurDate.Text = Convert.ToDateTime(dt.Rows[0]["PurchaseOrderDate"]).ToString("dd/MM/yyyy");
                }
                TxtTWANo.Text = dt.Rows[0]["TWANo"].ToString();
                if (Convert.ToString(dt.Rows[0]["TWADate"]) == "")
                {
                    TxtTWADate.Text = "";
                }
                else
                {
                    TxtTWADate.Text = Convert.ToDateTime(dt.Rows[0]["TWADate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(dt.Rows[0]["FromDate"]) == "")
                {
                    TxtFromDt.Text = "";
                }
                else
                {
                    TxtFromDt.Text = Convert.ToDateTime(dt.Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(dt.Rows[0]["ToDate"]) == "")
                {
                    TxtToDt.Text = "";
                }
                else
                {
                    TxtToDt.Text = Convert.ToDateTime(dt.Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(dt.Rows[0]["ExpectedDate"]) == "")
                {
                    TxtExpDate.Text = "";
                }
                else
                {
                    TxtExpDate.Text = Convert.ToDateTime(dt.Rows[0]["ExpectedDate"]).ToString("dd/MM/yyyy");
                }

                if (Convert.ToString(dt.Rows[0]["Fabrication"]) == "1")
                {
                    ChkFabrication.Checked = true;
                }
                else
                {
                    ChkFabrication.Checked = false;
                }

                if (Convert.ToString(dt.Rows[0]["DespatchClearance"]) == "1")
                {
                    ChkDespatch.Checked = true;
                }
                else
                {
                    ChkDespatch.Checked = false;
                }
                CmbFreight.Text = dt.Rows[0]["Freight"].ToString();
                CmbDelivery.Text = dt.Rows[0]["DeliveryTerms"].ToString();
                CmbDocmentation.Text = dt.Rows[0]["DocumentationRequired"].ToString();
                TxtPaymentTerms.Text = dt.Rows[0]["PaymentTerms"].ToString();
                TXtPac.Text = dt.Rows[0]["PackingInstructions"].ToString();
                TxtReqBy.Text = dt.Rows[0]["RequestBy"].ToString();
                TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();
            }
        }

        public void DisplayDtTable(string RequestNo)
        {
            GridOrder.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.OrderAcceptance1("",RequestNo, "", "SelectDt", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GridOrder.Rows.Add();
                    GridOrder[i + 1, 1] = dt.Rows[i]["PartNo"].ToString();
                    GridOrder[i + 1, 2] = dt.Rows[i]["PartName"].ToString();
                    GridOrder[i + 1, 3] = dt.Rows[i]["JobDescription"].ToString();
                    GridOrder[i + 1, 4] = dt.Rows[i]["Dimension"].ToString();
                    GridOrder[i + 1, 5] = dt.Rows[i]["Coating"].ToString();
                    GridOrder[i + 1, 6] = dt.Rows[i]["BaseThk"].ToString();
                    GridOrder[i + 1, 7] = dt.Rows[i]["Base"].ToString();
                    GridOrder[i + 1, 8] = dt.Rows[i]["Bend"].ToString();
                    GridOrder[i + 1, 9] = dt.Rows[i]["Qty"].ToString();
                    GridOrder[i + 1, 10] = dt.Rows[i]["DrawingRefNo"].ToString();
                    GridOrder[i + 1, 11] = dt.Rows[i]["Product"].ToString();
                    GridOrder[i + 1, 12] = dt.Rows[i]["WearFactor"].ToString();
                    GridOrder[i + 1, 13] = dt.Rows[i]["Chromium"].ToString();
                    GridOrder[i + 1, 14] = dt.Rows[i]["Carbon"].ToString();
                    GridOrder[i + 1, 15] = dt.Rows[i]["OtherKeyElement"].ToString();
                    GridOrder[i + 1, 16] = dt.Rows[i]["HardNessRockWell"].ToString();
                }
                SW.SWRowHeaderNocomp(GridOrder);
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTWADate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtExpDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtFromDt);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtToDt);
                    }
                    else
                    {
                        e.Handled = true;
                    }
                }
                else
                {
                    e.Handled = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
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
                        TxtFromDt.Clear();
                    }
                    else if (TxtFromDt.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtWorkOrderDate.Text), Convert.ToDateTime(TxtFromDt.Text), "WorkOrder Date") == false)
                        {
                            TxtFromDt.Text = "";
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
                        TxtToDt.Clear();
                    }
                    else if (TxtToDt.Text != "")
                    {
                        if (SW.EntryDtChk("TO Date", Convert.ToDateTime(TxtFromDt.Text), Convert.ToDateTime(TxtToDt.Text), "From Date") == false)
                        {
                            TxtToDt.Text = "";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ApprovedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("ApprovedBy");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location Code Should Not Be Empty");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("ApprovedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Location Code Should Not Be Empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GridOrder_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GridOrder.Row;
            if (GridOrder.ColSel == 2)
            {
                Callsearch("PartNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmOrderAcceptance");
                FrmV.ShowDialog(this);
            }

            if (e.KeyCode == Keys.F2)
            {
                if (GridOrder.Rows.Count > 1)
                {
                    SW.C1RowDelete(GridOrder);
                    SW.SWRowHeaderNocomp(GridOrder);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GridOrder);
                SW.SWRowHeaderNocomp(GridOrder);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GridOrder, GridOrder.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GridOrder);
            }
        }

    }
}
