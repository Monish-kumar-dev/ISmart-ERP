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
    public partial class FrmPlanVsActual : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
        String com;
        DataTable DtInsert = new DataTable();
        string Count = "";
        public FrmPlanVsActual()
        {
            InitializeComponent();
        }

        private void FrmPlanVsActual_Load(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Plan Vs Actual");
            StrAction = "Save";
            DTP.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            SW.SWFormButtonStatus(this, "Save");
            BtnSubmit.Enabled = true;
            TxtLocationName.Enabled = false;
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            DTP4.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP5.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            //Fill();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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
                        SW.SWComSearch("PlanVsActualCallsearch", "LocationCode", "Location", MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;

                    case "SLocation":
                        SW.SWComSearch("PlanVsActualCallsearch", "SLocation", "SLocation", "", "", "", "", "", "", "", "", "");
                        break;

                    case "SEntryNo":
                        SW.SWComSearch("PlanVsActualCallsearch", "SEntryNo", "SEntryNo", TxtSLocCode.Text, "", "", "", "", "", "", "", "");
                        break;

                    case "RequestBy":
                        SW.SWComSearch("PlanVsActualCallsearch", "RequestBy", "RequestBy", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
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
                        Fill();
                        break;

                    case "RequestBy":
                        TxtReqBy.Text = FrmViewNew.ListSubVar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmViewNew.listvar;
                        TxtSLocName.Text = FrmViewNew.ListSubVar;
                        break;


                    case "SEntryNo":
                        TxtSRequestNo.Text = FrmViewNew.listvar;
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
                        IncNo = SW.SWGetMaxCode("Tbl_PlanVsActualHd", "IncNo", "", "AccYear", SW.AccountYear(), "");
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

        private void TxtReqBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("RequestBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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

        private void TxtReqBy_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("RequestBy");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
                            FrmV.Show(this);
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

        private void TxtReqBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("RequestBy");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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

        public void Fill()
        {
            FlxFRProduct.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.PlanVsActual(TxtLocationCode.Text, "", "Fill",  DTP4.Text,DTP5.Text,"");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxFRProduct.Rows.Add();
                    FlxFRProduct[i + 1, 1] = dt.Rows[i]["jobCardNo"].ToString();
                    FlxFRProduct[i + 1, 2] = dt.Rows[i]["PartNo"].ToString();
                    FlxFRProduct[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                    FlxFRProduct[i + 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    FlxFRProduct[i + 1, 5] = dt.Rows[i]["JobCardQty"].ToString();
                    FlxFRProduct[i + 1, 6] = dt.Rows[i]["AcceptQty"].ToString();
                    FlxFRProduct[i + 1, 7] = dt.Rows[i]["Pending"].ToString();
                    FlxFRProduct[i + 1, 8] = dt.Rows[i]["PartType"].ToString();
                    FlxFRProduct[i + 1, 9] = "Click";
                    FlxFRProduct[i + 1, 11] = dt.Rows[i]["DeliveryPerformance"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxFRProduct);
            }
        }

        private void FlxFRProduct_Click(object sender, EventArgs e)
        {
            if (FlxFRProduct.ColSel == 9)
            {
                int selectedRow = FlxFRProduct.Row;
                String JobCard = Convert.ToString(FlxFRProduct[selectedRow, 1]);
                String Pending = Convert.ToString(FlxFRProduct[selectedRow, 6]);
                String JobCardQty = Convert.ToString(FlxFRProduct[selectedRow, 4]);
                Double Accept = Convert.ToDouble(FlxFRProduct[selectedRow, 5]);
                DataTable DT1 = new DataTable();
                DataTable DT2 = new DataTable();
                DT1 = BL.PlanVsActual(TxtLocationCode.Text, Convert.ToString(FlxFRProduct[selectedRow, 1]), "RetItemCode", "", "","");
                int row = DT1.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row - 1; i++)
                    {
                        String RetItemCode = DT1.Rows[i]["RetItemCode"].ToString();
                        String OpNo = DT1.Rows[i]["OpNo"].ToString();
                        DT2 = BL.PlanVsActual(TxtLocationCode.Text, Convert.ToString(FlxFRProduct[selectedRow, 1]), "ChkPending", "", "", RetItemCode);
                        Double ChkPending = Convert.ToDouble(DT2.Rows[0]["AcceptQty"]);
                        if (ChkPending > Accept)
                        {
                            MessageBox.Show("The Operations are Still Pending cant Close JobCard");
                            return;
                        }
                    }
                }
                //if (DT1.Rows.Count > 0)
                //{
                //    String RetItemCode = 
                //}
                if (MessageBox.Show("Do you want to close the Jobcard", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FlxFRProduct[selectedRow, 10] = "1";
                }
                else
                {
                    FlxFRProduct[selectedRow, 10] = "0";
                }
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

                if (TxtReqBy.Text == "")
                {
                    MessageBox.Show("RequestBy Should Not be empty", SW.strCompanyName, MessageBoxButtons.OK);
                    TxtReqBy.Focus();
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
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("PlannedQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ActualQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("PendingQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardClose", typeof(string)));
            DtData.Columns.Add(new DataColumn("DeliveryPerformance", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            if (StrAction == "Save")
            {
                for (int i = 1; i < FlxFRProduct.Rows.Count; i++)
                {
                    if (Convert.ToString(FlxFRProduct[i, 9]) == "1")
                    {
                        DRow = DtData.NewRow();
                        DRow["JobCardNo"] = Convert.ToString(FlxFRProduct[i, 1]);
                        DRow["PartNo"] = Convert.ToString(FlxFRProduct[i, 2]);
                        DRow["PartName"] = Convert.ToString(FlxFRProduct[i, 3]);
                        DRow["PlannedQty"] = Convert.ToString(FlxFRProduct[i, 5]);
                        DRow["ActualQty"] = Convert.ToString(FlxFRProduct[i, 6]);
                        DRow["PendingQty"] = Convert.ToString(FlxFRProduct[i, 7]);
                        DRow["JobCardClose"] = Convert.ToString(FlxFRProduct[i, 10]);
                        DRow["DeliveryPerformance"] = Convert.ToString(FlxFRProduct[i, 11]);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }

                if (DtAllocate.Rows.Count < 1)
                {
                    MessageBox.Show("Close Atleast one Jobcard");
                    return;
                }
            }

            if (StrAction == "Update")
            {
                for (int i = 1; i < FlxFRProduct.Rows.Count; i++)
                {
                        DRow = DtData.NewRow();
                        DRow["JobCardNo"] = Convert.ToString(FlxFRProduct[i, 1]);
                        DRow["PartNo"] = Convert.ToString(FlxFRProduct[i, 2]);
                        DRow["PartName"] = Convert.ToString(FlxFRProduct[i, 3]);
                        DRow["PlannedQty"] = Convert.ToString(FlxFRProduct[i, 5]);
                        DRow["ActualQty"] = Convert.ToString(FlxFRProduct[i, 6]);
                        DRow["PendingQty"] = Convert.ToString(FlxFRProduct[i, 7]);
                        DRow["JobCardClose"] = Convert.ToString(FlxFRProduct[i, 10]);
                        DRow["DeliveryPerformance"] = Convert.ToString(FlxFRProduct[i, 11]);
                        DRow["SINO"] = Convert.ToInt32(i + 1);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                }

                if (DtAllocate.Rows.Count < 1)
                {
                    MessageBox.Show("Close Atleast one Jobcard");
                    return;
                }
            }

            DataTable DtInsert = new DataTable();
            DtInsert = BL.PlanVsActual1(TxtLocationCode.Text, TxtLocationName.Text, com, TxtAccYear.Text, DTP.Text, TxtReqBy.Text, IncNo, MdlAuto.StrUserName, SW.SWDateNow(), FlagType, DtAllocate,DTP4.Text,DTP5.Text);
            MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            BtnSubmit.Text = "&Submit";
            DtData.Rows.Clear();
            SW.SWCntrlsClear(this);
            FlxFRProduct.Rows.Count = 1;
            FlxFRProduct.Rows.Count = 2;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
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
                        Callsearch("S");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                        return;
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
                            Callsearch("SEntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
                            FrmV.Show(this);
                        }
                    }

                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                        return;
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
                            Callsearch("SEntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "FrmPlanVsActual");
                            FrmV.Show(this);
                            e.Handled = true;
                        }
                    }
                    else
                    {
                        MessageBox.Show("LocationCode Should Not Be Empty");
                        return;
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.PlanVsActual(TxtSLocCode.Text, TxtSRequestNo.Text, "Get", DTP1.Text, DTP2.Text,"");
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.PlanVsActual("", "", "ShowAll", "", "","");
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

        private void FlxSFRProduct_MouseClick(object sender, MouseEventArgs e)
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
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(FlxSFRProduct[selectedRow, 1]));
                        DisplayDtTable(Convert.ToString(FlxSFRProduct[selectedRow, 1]));
                        SW.SWFormButtonStatus(this, "Update");
                        tabControl1.SelectedTab = Add;
                        FlxSFRProduct.Col = 1;

                    }
                    else if (FlxSFRProduct.ColSel == 5)
                    {
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        FlxSFRProduct.Col = 1;

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            //DeleteDtData = BL.SelectSupEnq("Delete", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "", "", "", MdlAuto.StrUserName, "", "", "");
                            DeleteDtData = BL.PlanVsActual("", Convert.ToString(FlxSFRProduct[selectedRow, 1]), "Delete", "", "", "");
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

        public void DisplayHeaderTable(String RequestNo)
        {
            DataTable dt = new DataTable();
            dt = BL.PlanVsActual("", RequestNo, "SelectHd", "", "","");
            if (dt.Rows.Count > 0)
            {
                if (Convert.ToString(dt.Rows[0]["Date"]) == "")
                {
                    DTP.Text = "";
                }
                else
                {
                    DTP.Text = (Convert.ToDateTime(dt.Rows[0]["Date"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["FromDt"]) == "")
                {
                    DTP4.Text = "";
                }
                else
                {
                    DTP4.Text = (Convert.ToDateTime(dt.Rows[0]["FromDt"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["ToDt"]) == "")
                {
                    DTP5.Text = "";
                }
                else
                {
                    DTP5.Text = (Convert.ToDateTime(dt.Rows[0]["ToDt"]).ToString("dd/MM/yyyy"));
                }
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtReqBy.Text = dt.Rows[0]["RequestBy"].ToString();
                TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
            }
        }

        public void DisplayDtTable(string RequestNo)
        {
            FlxFRProduct.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.PlanVsActual("", RequestNo, "SelectDt", "", "","");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxFRProduct.Rows.Add();
                    FlxFRProduct[i + 1, 1] = dt.Rows[i]["JobCardNo"].ToString();
                    FlxFRProduct[i + 1, 2] = dt.Rows[i]["PartNo"].ToString();
                    FlxFRProduct[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                    FlxFRProduct[i + 1, 3] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["PartNo"].ToString());
                    FlxFRProduct[i + 1, 5] = dt.Rows[i]["PlannedQty"].ToString();
                    FlxFRProduct[i + 1, 6] = dt.Rows[i]["ActualQty"].ToString();
                    FlxFRProduct[i + 1, 7] = dt.Rows[i]["PendingQty"].ToString();
                    FlxFRProduct[i + 1, 9] = "Click";
                    FlxFRProduct[i + 1, 10] = dt.Rows[i]["JobCardClose"].ToString();
                    FlxFRProduct[i + 1, 11] = dt.Rows[i]["DeliveryPerformance"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxFRProduct);
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            Filldt = BL.PlanVsActual(TxtSLocCode.Text, TxtSRequestNo.Text, "FillGrid", DTP1.Text, DTP2.Text,"");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }
    }
}
