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
    public partial class FrmMachineWorkingHours : Form
    {
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        SWOTCommon SW = new SWOTCommon();
        int _intIncNo;
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        DataTable DtInsert1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;

        public FrmMachineWorkingHours()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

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

        public void ChangeRecord(String StrAction)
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
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_MachineHours", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtPurIndNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtAccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
                txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftType", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShiftHours", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductionHours", typeof(string)));
            DtData.Columns.Add(new DataColumn("RemainingHours", typeof(string)));
            DtData.Columns.Add(new DataColumn("TotalRemainingHours", typeof(string)));
           // DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            if (FlexPackingSlipNew.Rows.Count > 2)
            {
                for (int i = 2; i < FlexPackingSlipNew.Rows.Count; i++)
                {
                    for (int j = 3; j < FlexPackingSlipNew.Cols.Count - 3; j+=3)
                    {
                       
                            DRow = DtData.NewRow();
                            DRow["EntryNo"] = Convert.ToString(com);
                            DRow["MachineCode"] = Convert.ToString(FlexPackingSlipNew[i,1]);
                            DRow["ShiftType"] = Convert.ToString(FlexPackingSlipNew[0, j]);
                            DRow["ShiftHours"] = Convert.ToString(FlexPackingSlipNew[i, j]);
                            DRow["ProductionHours"] = Convert.ToString(FlexPackingSlipNew[i, j + 1]);
                            DRow["RemainingHours"] = Convert.ToString(FlexPackingSlipNew[i, j + 2]);
                            DRow["TotalRemainingHours"] = Convert.ToString(FlexPackingSlipNew[i, FlexPackingSlipNew.Cols.Count - 2]);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        
                    }
                }
            }
           
            DtInsert = BL.MachineHours(com, txtDt.Text, TxtLocationCode.Text, Convert.ToDateTime(TxtFromDate.Text).ToString("dd/MM/yyyy"), txtAccyr.Text,_intIncNo,
            SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            FlagType, DtAllocate, DtAllocate1);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show(com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                FlexPackingSlipNew.Rows.Count = 1;
                FlexPackingSlipNew.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "MachineHours");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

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

            for (int i = 2; i < FlexPackingSlipNew.Rows.Count; i++)
            {
                var Results1 = from row in DtData1.AsEnumerable()
                               where ((row.Field<string>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i, 1])) &&
                               Convert.ToString(FlexPackingSlipNew[i, FlexPackingSlipNew.Cols.Count - 2]) != "00:00:00")
                               select row;
                DataTable Found1 = new DataTable();
                if (Results1.Any())
                {
                    Found1 = Results1.CopyToDataTable();
                }
                if (Convert.ToString(FlexPackingSlipNew[i, FlexPackingSlipNew.Cols.Count - 2]) != "00:00:00")
                {
                    if (Found1.Rows.Count > 0)
                    {

                    }
                    else
                    {
                        MessageBox.Show("Machine Idle Hours should Not be Empty");
                        return;
                    }
                }
                Found1.Rows.Clear();
            }

            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtLocationCode.Focus();
            }
            else
            {

                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(FlexPackingSlipNew)))
                    {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);

                            }
                    }
                }

            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "DespatchPlanNo":
                        SW.SWComSearch("select distinct a.MachineCode,b.MachineName from Tbl_PrdEntJob a,Tbl_MachineHd b where a.MachineCode=b.MachineCode", "DespatchPlanNo", "a.MachineCode", "b.MachineName", this, "where", "Machine Code", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Reason":
                        SW.SWComSearch("select ReasonCode,ReasonName  from Tbl_Reason where ReasonType in ('Quality','Idle Reason')", "Reason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SEntryNo":
                        SW.SWComSearch("select EntryNo,FromDate from Tbl_MachineHours", "SEntryNo", "EntryNo", "FromDate", this, "where", "Entry No", "Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "DespatchPlanNo":
                        TxtDespatchPlanNo.Text = FrmView.listvar;
                        TxtPlanDt.Text = FrmView.ListSubVar;
                        break;

                    case "Reason":
                        if (SW.SWGridCheckReapted(GrdReason, FrmView.listvar, 0))
                        {
                            GrdReason.Rows.Add();
                            int RowCount = GrdReason.RowCount;
                            GrdReason.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdReason.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdReason.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdReason.CurrentCell = GrdReason.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "SEntryNo":
                        TxtSPackingNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdFill()
        {
            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.FixedOnly;
            FlexPackingSlipNew.Rows.Count = 2;
            FlexPackingSlipNew.Rows.Fixed = 2;
            FlexPackingSlipNew.Cols.Count = 3;
            FlexPackingSlipNew.Cols.Fixed = 3;

            FlexPackingSlipNew[0, 0] = "SL NO";
            FlexPackingSlipNew[1, 0] = "SL NO";
            FlexPackingSlipNew[0, 1] = "Machine Code";
            FlexPackingSlipNew[1, 1] = "Machine Code";
            FlexPackingSlipNew[0, 2] = "Machine Name";
            FlexPackingSlipNew[1, 2] = "Machine Name";
            FlexPackingSlipNew.AutoSizeCols();

            DataTable Dt = new DataTable();
            Dt = BL.SelectShiftMaster("", "Fill");

            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                     FlexPackingSlipNew.Cols.Count += 3;
                     FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = Dt.Rows[i]["ShiftName"].ToString();
                     FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 2] = Dt.Rows[i]["ShiftName"].ToString();
                     FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 3] = Dt.Rows[i]["ShiftName"].ToString();
                     FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 3] = "Shift Hours";
                     FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 2] = "Production Hours";
                     FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 1] = "Remaining Hours";
                }
            }
            FlexPackingSlipNew.Cols.Count += 3;
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 3] = "Availibilty hours";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 3] = "Availibilty hours";
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 2] = "Remaining Hours";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 2] = "Remaining Hours";
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = "Reason";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 1] = "Reason";

            //FlexPackingSlipNew[0, 3] = "Machine Availibilty hours";
            //FlexPackingSlipNew[1, 3] = "Machine Availibilty hours";
            //FlexPackingSlipNew[0, 4] = "Remaining Hours";
            //FlexPackingSlipNew[1, 4] = "Remaining Hours";
            //FlexPackingSlipNew[0, 5] = "Reasion";
            //FlexPackingSlipNew[1, 5] = "Reasion";

            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.FixedOnly;
            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.Free;
            FlexPackingSlipNew.Cols[0].AllowMerging = true;
            FlexPackingSlipNew.Cols[1].AllowMerging = true;
            FlexPackingSlipNew.Cols[2].AllowMerging = true;
            FlexPackingSlipNew.Rows[0].AllowMerging = true;
            FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 3].AllowMerging = true;
            FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 2].AllowMerging = true;
            //FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].AllowMerging = true;
            //FlexPackingSlipNew.Cols[4].AllowMerging = true;
            //FlexPackingSlipNew.Cols[5].AllowMerging = true;
            ////FlexPackingSlipNew.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            
        }
        private void FrmPackingListNew_Load(object sender, EventArgs e)
        {
            TxtLocationCode.Focus();
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GrdFill();

            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ReasonName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("IdleHours", typeof(string)));

            DTP1.Text = Convert.ToString(SW.SWDateNow());
            txtDt.Text = Convert.ToString(SW.SWDateNow());
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                FrmV.ShowDialog(this);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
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
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String PackingSlipNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.MachineHoursEdit(PackingSlipNo, "Selecthd");
                if (dt.Rows.Count > 0)
                {

                       TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                       TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                       if (Convert.ToString(dt.Rows[0]["FromDate"]) == "")
                       {
                           TxtFromDate.Text = "";
                       }
                       else
                       {
                           TxtFromDate.Text = Convert.ToDateTime(dt.Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                       }

                       txtAccyr.Text = dt.Rows[0]["AccYear"].ToString();

                       if (Convert.ToString(dt.Rows[0]["EntDate"]) == "")
                       {
                           txtDt.Text = "";
                       }
                       else
                       {
                           txtDt.Text = Convert.ToDateTime(dt.Rows[0]["EntDate"]).ToString("dd/MM/yyyy");
                       }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayInnerTable(String PackingSlipNo)
        {
            DataTable Dt = new DataTable();
            DataRow DRow = null;
            DtData1.Rows.Clear();
            DtData1 = BL.MachineHoursEdit(PackingSlipNo, "SelectDtInner");
           
        }
        private void DisplayDtTable(String PackingSlipNo)
        {
            try
            {
                GrdFill();
                FlexPackingSlipNew.AllowMerging = AllowMergingEnum.FixedOnly;
                FlexPackingSlipNew.Rows.Count = 2;
                FlexPackingSlipNew.Rows.Fixed = 2;
                FlexPackingSlipNew.Cols.Count = 3;
                FlexPackingSlipNew.Cols.Fixed = 3;

                FlexPackingSlipNew[0, 0] = "SL NO";
                FlexPackingSlipNew[1, 0] = "SL NO";
                FlexPackingSlipNew[0, 2] = "Machine Code";
                FlexPackingSlipNew[1, 2] = "Machine Code";
                FlexPackingSlipNew[0, 1] = "Machine Name";
                FlexPackingSlipNew[1, 1] = "Machine Name";
                FlexPackingSlipNew.AutoSizeCols();

                DataTable Dt1 = new DataTable();
                Dt1 = BL.SelectShiftMaster("", "Fill");
                DataTable Dt2 = new DataTable();
                Dt2 = BL.MachineHours1(PackingSlipNo, "GetMachineCode", "", "");
                DataTable Dt3 = new DataTable();
                Dt3 = BL.MachineHours1(PackingSlipNo, "GetRemainingHours", "", "");
                DataTable DS = new DataTable();
                DS = BL.MachineHours1(PackingSlipNo, "SelectMachinehours", "", "");

                if (Dt1.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt1.Rows.Count; i++)
                    {
                        FlexPackingSlipNew.Cols.Count += 3;
                        FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = Dt1.Rows[i]["ShiftName"].ToString();
                        FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 2] = Dt1.Rows[i]["ShiftName"].ToString();
                        FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 3] = Dt1.Rows[i]["ShiftName"].ToString();
                        FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 3] = "Shift Hours";
                        FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 2] = "Production Hours";
                        FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 1] = "Remaining Hours";
                        FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Visible = false;
                        FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 2].Visible = false;
                        FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 3].Visible = false;
                    }
                    FlexPackingSlipNew.Cols.Count += 4;
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 4] = "Availibilty Hours";
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 4] = "Availibilty Hours";
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 3] = "Production hours";
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 3] = "Production hours";
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 2] = "Remaining Hours";
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 2] = "Remaining Hours";
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = "Reason";
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 1] = "Reason";

                    int Colscount = FlexPackingSlipNew.Cols.Count;
                    if (Dt2.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt2.Rows.Count; i++)
                        {
                            FlexPackingSlipNew.Rows.Add();
                            FlexPackingSlipNew[i + 2, 0] = Dt2.Rows[i]["RowNumber"].ToString();
                            FlexPackingSlipNew[i + 2, 2] = Dt2.Rows[i]["MachineCode"].ToString();
                            FlexPackingSlipNew[i + 2, 1] = Dt2.Rows[i]["MachineName"].ToString();
                        }

                    }

                    if (DS.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt2.Rows.Count; i++)
                        {
                            for (int j = 3; j < Colscount - 4; j += 3)
                            {
                                var result = from row in DS.AsEnumerable()
                                             where ((row.Field<String>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i + 2, 2])) &&
                                             (row.Field<String>("Shift") == Convert.ToString(FlexPackingSlipNew[0, j])))
                                             select row;
                                DataTable Found2 = new DataTable();
                                if (result.Any())
                                {
                                    Found2 = result.CopyToDataTable();
                                }
                                if (Found2.Rows.Count > 0)
                                {
                                    //for (int k = 0; k < Found2.Rows.Count; k++)
                                    //{
                                    FlexPackingSlipNew[i + 2, j] = Found2.Rows[0]["TotalWorkingTime"].ToString();
                                    FlexPackingSlipNew[i + 2, j + 1] = Found2.Rows[0]["PITotal"].ToString();
                                    FlexPackingSlipNew[i + 2, j + 2] = Found2.Rows[0]["ITotal"].ToString();
                                    //}
                                }
                                else
                                {
                                    FlexPackingSlipNew[i + 2, j] = "00:00:00";
                                    FlexPackingSlipNew[i + 2, j + 1] = "00:00:00";
                                    FlexPackingSlipNew[i + 2, j + 2] = "00:00:00";
                                }
                            }
                        }
                    }

                    //Remaining Hours
                    if (DS.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt3.Rows.Count; i++)
                        {
                            for (int j = Colscount - 2; j < Colscount; j++)
                            {
                                if (Convert.ToString(FlexPackingSlipNew[0, j]) == "Remaining Hours" || Convert.ToString(FlexPackingSlipNew[0, j]) == "Production Hours")
                                {
                                    var result = from row in Dt3.AsEnumerable()
                                                 where ((row.Field<String>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i + 2, 2])))
                                                 select row;

                                    DataTable Found2 = new DataTable();
                                    if (result.Any())
                                    {
                                        Found2 = result.CopyToDataTable();
                                    }
                                    if (Found2.Rows.Count > 0)
                                    {
                                        FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 2] = Found2.Rows[0]["ITotal"].ToString();
                                        FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 3] = Found2.Rows[0]["PITotal"].ToString();
                                    }
                                    else
                                    {
                                        FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 2] = "00:00:00";
                                        FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 3] = "00:00:00";
                                    }
                                }
                            }
                        }
                    }

                    //avalablity hours
                    if (DS.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt2.Rows.Count; i++)
                        {
                            for (int j = Colscount - 4; j < Colscount; j++)
                            {
                                if (Convert.ToString(FlexPackingSlipNew[0, j]) == "Availibilty Hours")
                                {
                                    var result = from row in Dt2.AsEnumerable()
                                                 where ((row.Field<String>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i + 2, 2])))
                                                 select row;

                                    DataTable Found2 = new DataTable();
                                    if (result.Any())
                                    {
                                        Found2 = result.CopyToDataTable();
                                    }
                                    if (Found2.Rows.Count > 0)
                                    {
                                        FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 4] = Found2.Rows[0]["TotalAvalabilityHours"].ToString();
                                        FlexPackingSlipNew[i + 2, Colscount - 1] = "Click";
                                    }
                                }
                            }
                        }
                    }

                    //FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = "Click";
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Width = 80;
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].StyleNew.BackColor = Color.DarkGray;
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Style.Border.Style = BorderStyleEnum.Double;
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Style.Border.Color = Color.Black;


                    FlexPackingSlipNew.AllowMerging = AllowMergingEnum.FixedOnly;
                    FlexPackingSlipNew.AllowMerging = AllowMergingEnum.Free;
                    FlexPackingSlipNew.AutoSizeCols();
                    FlexPackingSlipNew.Cols[0].AllowMerging = true;
                    FlexPackingSlipNew.Cols[1].AllowMerging = true;
                    FlexPackingSlipNew.Cols[2].AllowMerging = true;
                    FlexPackingSlipNew.Rows[0].AllowMerging = true;
                    //FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 3].AllowMerging = true;
                    //FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 2].AllowMerging = true;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable dt = new DataTable();
            dt = BL.MachineHoursEdit("", "FillGrid");
            FlexGrdEPackingS.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlexGrdEPackingS.Rows.Add();
                    FlexGrdEPackingS[y, "EntryNo"] = dt.Rows[i]["EntryNo"].ToString();
                    FlexGrdEPackingS[y, "FromDate"] = Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNocomp(FlexGrdEPackingS);
            }
        }
        private void FlexGrdPurIndNo_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdEPackingS.MouseRow > 0)
                {

                    for (int i = 0; i < FlexGrdEPackingS.Rows.Count - 1; i++)
                    {
                        int Selectedrow = FlexGrdEPackingS.Row;
                        if (Selectedrow >= 1)
                        {
                            if (Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]) != "")
                            {
                                if (FlexGrdEPackingS.ColSel == 3)
                                {
                                    SW.SetFunctionalrights("Marketing", "Packing Slip");
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                                    string sp = Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]);
                                    string[] no = sp.Split('/');
                                    txtPurIndNo.Text = no[0].Substring(no[0].Length - 5, 5);
                                    txtDt.Text = Convert.ToString(FlexGrdEPackingS[Selectedrow, 2]);
                                    TxtDespatchPlanNo.Text = Convert.ToString(FlexGrdEPackingS[Selectedrow, 3]);

                                    DisplayHeaderTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 2]));
                                    DisplayInnerTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    TblCtrlPurIndNote.SelectedTab = Add;
                                    SW.SWFormButtonStatus(this, "Update");
                                    FlexGrdEPackingS.Col = 1;
                                    BtnSubmit.Enabled = false;
                                }
                                //else if (FlexGrdEPackingS.ColSel == 4)
                                //{
                                //    SW.SetFunctionalrights("Marketing", "Packing Slip");
                                //    if (MdlAuto.StrDelete == "0")
                                //    {
                                //        MessageBox.Show("Delete not allowed", CompanyName);
                                //        return;
                                //    }
                                //      FlexGrdEPackingS.Col = 1;
                                //        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                //        {

                                //            String StrDeleteErrorResult;
                                //            DataTable DeleteDtData = new DataTable();
                                //            DeleteDtData = BL.SelectPackingSlip(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]),"Delete");
                                //            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                //            if (StrDeleteErrorResult == "547")
                                //            {
                                //                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                //            }
                                //            else if (StrDeleteErrorResult == "No Error")
                                //            {
                                //                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                //                TxtSPackingNo.Clear();
                                //                SW.SWCntrlsClear(this);
                                //                StrAction = "Save";
                                //                SW.SWFormButtonStatus(this, "Save");
                                //                TxtLocationCode.Focus();
                                //                FillGrid();
                                //                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                //                FlexGrdEPackingS.Col = 1;
                                //            }
                                //            else
                                //            {
                                //                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                //            }

                                //        }
                                    
                                //}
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

        private void TxtDespatchPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DespatchPlanNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDespatchPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("DespatchPlanNo");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DespatchPlanNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDespatchPlanNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSPackingSlipNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPackingNo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.MachineHoursEdit(TxtSPackingNo.Text, "TextChange");
                    //dt = BL.SelectPackingSlip(TxtSPackingNo.Text, "TextChange");
                    SW.SWRowHeaderNocomp(FlexGrdEPackingS);
                    FlexGrdEPackingS.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            FlexGrdEPackingS.Rows.Add();
                            FlexGrdEPackingS[y, "EntryNo"] = dt.Rows[i]["EntryNo"].ToString();
                            FlexGrdEPackingS[y, "FromDate"] = dt.Rows[i]["FromDate"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlexPackingSlipNew);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void TblCtrlPurIndNote_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlPurIndNote.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                    CodeGen();
                }
                else
                {
                   
                    if (StrAction == "Cancel")
                    {
                        FlexPackingSlipNew.Rows.Count = 1;
                        FlexPackingSlipNew.Rows.Count = 2;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FillGrid();
                        CodeGen();
                         
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPackingSlipNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPackingSlipNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("SEntryNo");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SEntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    
    
        private void FlexPackingSlipNew_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    if (FlexPackingSlipNew.RowSel >= 1)
            //    {
            //        int SelectedRow = FlexPackingSlipNew.Row;
            //        if (!string.IsNullOrEmpty(Convert.ToString(FlexPackingSlipNew[SelectedRow, 1])))
            //        {
            //            if (FlexPackingSlipNew.ColSel == 2)
            //            {
            //                TxtInnerEntry.Text = txtPurIndNo.Text;
            //                TxtPackage.Text = Convert.ToString(FlexPackingSlipNew[SelectedRow,1]);

            //                FlexPackingSlipNew.Visible = false;
            //                PanlWork.Visible = true;
            //                PanlWork.BringToFront();
            //                GrdPlan.Rows.Count = 1;
            //                GrdPlan.Rows.Count = 2;
            //                if (DtData1.Rows.Count >= 1)
            //                {
            //                    FillInnerGrid(DtData1, "DtData1");
            //                }
                           
            //            }
            //        }
            //    }
            //}

            //catch (Exception Ex)
            //{
            //    MessageBox.Show(Ex.Message.ToString());
            //}
        }

   

  

 

   
        private void FlexPackingSlipNew_LeaveCell(object sender, EventArgs e)
        {
            //CalMattotal();
        }


     

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexPackingSlipNew.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FlexPackingSlipNew.Rows.Count = 2;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                 
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPackingListNew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtFromDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;

            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtFromDate);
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtFromDate.Text == "")
            {
                MessageBox.Show("From Date Should Not be Empty");
                return;
            }

            DataTable dtnew = new DataTable();
            dtnew = BL.MachineHoursEdit(TxtFromDate.Text, "GetDate");
            if (dtnew.Rows.Count > 0)
            {
                MessageBox.Show("This date was already processed");
                return;
            }

            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.FixedOnly;
            FlexPackingSlipNew.Rows.Count = 2;
            FlexPackingSlipNew.Rows.Fixed = 2;
            FlexPackingSlipNew.Cols.Count = 3;
            FlexPackingSlipNew.Cols.Fixed = 3;

            FlexPackingSlipNew[0, 0] = "SL NO";
            FlexPackingSlipNew[1, 0] = "SL NO";
            FlexPackingSlipNew[0, 2] = "Machine Code";
            FlexPackingSlipNew[1, 2] = "Machine Code";
            FlexPackingSlipNew[0, 1] = "Machine Name";
            FlexPackingSlipNew[1, 1] = "Machine Name";
            FlexPackingSlipNew.AutoSizeCols();

            DataTable Dt1 = new DataTable();
            Dt1 = BL.SelectShiftMaster("", "Fill");
            DataTable Dt2 = new DataTable();
            Dt2 = BL.MachineHours1(TxtFromDate.Text, "GetMachineCode", "", "");
            DataTable Dt3 = new DataTable();
            Dt3 = BL.MachineHours1(TxtFromDate.Text, "GetRemainingHours", "", "");
            DataTable DS = new DataTable();
            DS = BL.MachineHours1(TxtFromDate.Text, "SelectMachinehours", "", "");

            if (Dt1.Rows.Count > 0)
            {
                for (int i = 0; i < Dt1.Rows.Count; i++)
                {
                    FlexPackingSlipNew.Cols.Count += 3;
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = Dt1.Rows[i]["ShiftName"].ToString();
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 2] = Dt1.Rows[i]["ShiftName"].ToString();
                    FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 3] = Dt1.Rows[i]["ShiftName"].ToString();
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 3] = "Shift Hours";
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 2] = "Production Hours";
                    FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 1] = "Remaining Hours";
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 3].Visible = false;
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 2].Visible = false;
                    FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Visible = false;
                   
                }
            }
            FlexPackingSlipNew.Cols.Count += 4;
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 4] = "Availibilty Hours";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 4] = "Availibilty Hours";
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 3] = "Production hours";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 3] = "Production hours";
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 2] = "Remaining Hours";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 2] = "Remaining Hours";
            FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = "Reason";
            FlexPackingSlipNew[1, FlexPackingSlipNew.Cols.Count - 1] = "Reason";

         
            int Colscount = FlexPackingSlipNew.Cols.Count;
            if (Dt2.Rows.Count > 0)
            {
                for (int i = 0; i < Dt2.Rows.Count; i++)
                {
                    FlexPackingSlipNew.Rows.Add();
                    FlexPackingSlipNew[i + 2, 0] = Dt2.Rows[i]["RowNumber"].ToString();
                    FlexPackingSlipNew[i + 2, 2] = Dt2.Rows[i]["MachineCode"].ToString();
                    FlexPackingSlipNew[i + 2, 1] = Dt2.Rows[i]["MachineName"].ToString();
                }

            }

            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < Dt2.Rows.Count; i++)
                {
                    for (int j = 3; j < Colscount - 4; j+=3)
                    {
                        var result = from row in DS.AsEnumerable()
                                     where ((row.Field<String>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i + 2, 2])) &&
                                     (row.Field<String>("Shift") == Convert.ToString(FlexPackingSlipNew[0, j])))
                                     select row;
                        DataTable Found2 = new DataTable();
                        if (result.Any())
                        {
                            Found2 = result.CopyToDataTable();
                        }
                        if (Found2.Rows.Count > 0)
                        {
                            //for (int k = 0; k < Found2.Rows.Count; k++)
                            //{
                            FlexPackingSlipNew[i + 2, j] = Found2.Rows[0]["TotalWorkingTime"].ToString();
                            FlexPackingSlipNew[i + 2, j + 1] = Found2.Rows[0]["PITotal"].ToString();
                            FlexPackingSlipNew[i + 2, j + 2] = Found2.Rows[0]["ITotal"].ToString();
                            //}
                        }
                        else
                        {
                            FlexPackingSlipNew[i + 2, j] = "00:00:00";
                            FlexPackingSlipNew[i + 2, j + 1] = "00:00:00";
                            FlexPackingSlipNew[i + 2, j + 2] = "00:00:00";
                        }
                    }
                }
            }

      
            //Remaining Hours
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < Dt3.Rows.Count; i++)
                {
                    for (int j = Colscount - 2; j < Colscount; j++)
                    {
                        if (Convert.ToString(FlexPackingSlipNew[0, j]) == "Remaining Hours" || Convert.ToString(FlexPackingSlipNew[0, j]) == "Production Hours")
                        {
                            var result = from row in Dt3.AsEnumerable()
                                         where ((row.Field<String>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i + 2, 2])) )
                                         select row;

                            DataTable Found2 = new DataTable();
                            if (result.Any())
                            {
                                Found2 = result.CopyToDataTable();
                            }
                            if (Found2.Rows.Count > 0)
                            {
                                FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 2] = Found2.Rows[0]["ITotal"].ToString();
                                FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 3] = Found2.Rows[0]["PITotal"].ToString();
                            }
                            else
                            {
                                FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 2] = "00:00:00";
                                FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 3] = "00:00:00";
                            }
                        }
                    }
                }
            }
        

            //if (DS.Rows.Count > 0)
            //{
            //    for (int i = 0; i < Dt2.Rows.Count; i++)
            //    {
            //        String Othours12 = "0";
            //        String Othours13 = "0";
            //        double TmpTimeHours1 = 0.00;
            //        double TmpTimeMin1 = 0.00;


            //        double TotalTimeHours1 = 0.00;
            //        double TotalTimeMIN1 = 0.00;
            //        String Total16 = "00:00:00";
            //        for (int j = 3; j < Colscount - 3; j++)
            //        {
            //            if (Convert.ToString(FlexPackingSlipNew[1, j]) == "Remaining Hours")
            //            {
            //                Othours12 = Convert.ToString(FlexPackingSlipNew[i + 2, j]).Substring(0, 2);
            //                Othours13 = Convert.ToString(FlexPackingSlipNew[i + 2, j]).Substring(3, 2);
            //                //TmpTime = new TimeSpan(int.Parse(Othours), int.Parse(Othours1), 0);
            //                TmpTimeHours1 = int.Parse(Othours12);
            //                TmpTimeMin1 = int.Parse(Othours13);
            //                TotalTimeHours1 += TmpTimeHours1;
            //                TotalTimeMIN1 += TmpTimeMin1;
            //                if (TotalTimeMIN1 >= 60)
            //                {
            //                    double n = (TotalTimeMIN1) % 60;
            //                    TotalTimeMIN1 = n;
            //                    TotalTimeHours1 = TotalTimeHours1 + 1;
            //                    Total16 = TotalTimeHours1 + ":" + TotalTimeMIN1 + ":" + 00;
            //                }

            //                else
            //                {
            //                    Total16 = TotalTimeHours1 + ":" + TotalTimeMIN1 + ":" + 00;
            //                }
            //            }
            //        }
            //        FlexPackingSlipNew[i + 2, Colscount - 2] = Total16;
            //        FlexPackingSlipNew[i + 2, Colscount - 1] = "Click";
            //    }
            //}


            //avalablity hours
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < Dt2.Rows.Count; i++)
                {
                    for (int j = Colscount - 4; j < Colscount; j++)
                    {
                        if (Convert.ToString(FlexPackingSlipNew[0, j]) == "Availibilty Hours")
                        {
                        var result = from row in Dt2.AsEnumerable()
                                     where ((row.Field<String>("MachineCode") == Convert.ToString(FlexPackingSlipNew[i + 2, 2])))
                                     select row;

                         DataTable Found2 = new DataTable();
                            if (result.Any())
                            {
                                Found2 = result.CopyToDataTable();
                            }
                            if (Found2.Rows.Count > 0)
                            {
                                FlexPackingSlipNew[i + 2, FlexPackingSlipNew.Cols.Count - 4] = Found2.Rows[0]["TotalAvalabilityHours"].ToString();
                                FlexPackingSlipNew[i + 2, Colscount - 1] = "Click";
                            }
                        }
                    }
                }
            }

            //FlexPackingSlipNew[0, FlexPackingSlipNew.Cols.Count - 1] = "Click";
            FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Width = 80;
            FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].StyleNew.BackColor = Color.DarkGray;
            FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Style.Border.Style = BorderStyleEnum.Double;
            FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].Style.Border.Color = Color.Black;


            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.FixedOnly;
            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.Free;
            FlexPackingSlipNew.AutoSizeCols();
            //FlexPackingSlipNew.Cols[0].AllowMerging = true;
            //FlexPackingSlipNew.Cols[1].AllowMerging = true;
            //FlexPackingSlipNew.Cols[2].AllowMerging = true;
            FlexPackingSlipNew.Rows[0].AllowMerging = true;
            FlexPackingSlipNew.Rows[1].AllowMerging = true;
            //FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 4].AllowMerging = true;
            //FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 3].AllowMerging = true;
            //FlexPackingSlipNew.Cols[FlexPackingSlipNew.Cols.Count - 1].AllowMerging = true;
            
        }

        private void DtPFrom_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFromDate.Text = Convert.ToDateTime(DtPFrom.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FlexPackingSlipNew_Click_1(object sender, EventArgs e)
        {
            if (FlexPackingSlipNew.ColSel == FlexPackingSlipNew.Cols.Count - 1)
            {
                int CurrentRow =FlexPackingSlipNew.Row;
                if (CurrentRow >= 2)
                {
                    GrpIdle.Visible = true;
                    TxtIdle.Text = Convert.ToString(FlexPackingSlipNew[CurrentRow, FlexPackingSlipNew.Cols.Count - 2]);
                    if (DtData1.Rows.Count >= 1)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                }
            }
        }

        private void GrdReason_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Reason");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {  
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Reason");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdReason_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Reason");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelIdle_Click(object sender, EventArgs e)
        {
            try
            {
                GrpIdle.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnOkIdle_Click(object sender, EventArgs e)
        {
            String totidletime = "";
            try
            {
                int CurrentRow = FlexPackingSlipNew.Row;
                //GrpIdle.Visible = true;
                //TxtIdle.Text = Convert.ToString(FlexPackingSlipNew[CurrentRow, FlexPackingSlipNew.Cols.Count - 2]);

                DateTime IdelTime, counttime;
                counttime = Convert.ToDateTime(GrdReason.Rows[0].Cells[2].Value);
                //GrdJobcard.CurrentRow.Cells[11].Value = Convert.ToDateTime(GrdJobcard.CurrentRow.Cells[11].Value).ToString("HH:mm:ss");
                FlexPackingSlipNew[CurrentRow, FlexPackingSlipNew.Cols.Count - 2] = Convert.ToDateTime(FlexPackingSlipNew[CurrentRow, FlexPackingSlipNew.Cols.Count - 2]).ToString("HH:mm:ss");
                IdelTime = Convert.ToDateTime(FlexPackingSlipNew[CurrentRow, FlexPackingSlipNew.Cols.Count - 2]);

                DataTable DtDatidle = new DataTable();
                DataRow DRow = null;
                DtDatidle.Columns.Add(new DataColumn("Timess", typeof(string)));



                for (int i = 0; i < GrdReason.Rows.Count - 1; i++)
                {


                    if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReason.Rows[i].Cells[2].Value = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                        GrdReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        GrdReason.Rows[i].Cells[2].Value = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                        counttime = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value);

                    }
                    DRow = DtDatidle.NewRow();
                    DRow["Timess"] = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                    DtDatidle.Rows.Add(DRow);




                }
                DataTable dt = new DataTable();
                dt = BL.MachineHoursIdleEntry(DtDatidle);
                if (dt.Rows.Count > 0)
                {

                    totidletime = Convert.ToDateTime(dt.Rows[0]["timess"]).ToString("HH:mm:ss");

                }


                if (Convert.ToDateTime(IdelTime).ToString("HH:mm:ss") == totidletime.ToString())
                {
                    DataTable_Reason();
                    GrpIdle.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Idle Hours::" + Convert.ToDateTime(IdelTime).ToString("HH:mm:ss"), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdReason.CurrentRow.Cells[2].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_Reason()
        {
            try
            {
                int CurrentRow = FlexPackingSlipNew.Row;
                string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
                ReasonDataDel(DtData1);

                for (int i = 0; i < GrdReason.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["EntryNo"] = Convert.ToString(com);
                    DRow1["MachineCode"] = Convert.ToString(FlexPackingSlipNew[CurrentRow, 1]);
                    DRow1["ReasonCode"] = Convert.ToString(GrdReason.Rows[i].Cells[0].Value);
                    DRow1["ReasonName"] = Convert.ToString(GrdReason.Rows[i].Cells[1].Value);
                    DRow1["IdleHours"] = Convert.ToString(GrdReason.Rows[i].Cells[2].Value);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void ReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                int CurrentRow = FlexPackingSlipNew.Row;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(txtPurIndNo.Text) + "/" + Convert.ToString(txtAccyr.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(FlexPackingSlipNew[CurrentRow, 1]);
                        if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == VntSchNo & (DtData1.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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


        private void FillInnerGrid(DataTable DataTab, string st)
        {
            int CurrentRow = FlexPackingSlipNew.Row;
            if (!string.IsNullOrEmpty(Convert.ToString(FlexPackingSlipNew[CurrentRow, 1])))
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdReason.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {       
                        if ((DtData1.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text.Trim()) &
                            (DtData1.Rows[inti]["MachineCode"].ToString() == Convert.ToString(FlexPackingSlipNew[CurrentRow, 1])))
                        {
                            GrdReason.Rows.Add();
                            GrdReason.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                            GrdReason.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                            GrdReason.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IdleHours"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }

        private void TxtSPackingNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWorkingHours");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            DataTable dt = new DataTable();
            dt = BL.MachineHoursEdit("", "ShowAll");
            FlexGrdEPackingS.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlexGrdEPackingS.Rows.Add();
                    FlexGrdEPackingS[y, "EntryNo"] = dt.Rows[i]["EntryNo"].ToString();
                    FlexGrdEPackingS[y, "FromDate"] = Convert.ToDateTime(dt.Rows[i]["FromDate"]).ToString("dd/MM/yyyy");
                }
                SW.SWRowHeaderNocomp(FlexGrdEPackingS);
            }
        }
    }
}
