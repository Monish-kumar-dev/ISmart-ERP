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
    public partial class FrmQualityControl : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable Data1 = new DataTable();
        DataTable DataAllocate1 = new DataTable();
        String StrAction, RProcessNo;
        DataTable dt = new DataTable();
        int _intIncNo;
        String TmpInc;

        int i, IncNo;
        string ErrorResult, StrErrorResult;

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
        public FrmQualityControl()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtInspectedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmQualityControl_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();
                GrdDetails();
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
                GrdQualityControl[0, 0] = "SI.No";
                GrdQualityControl[1, 0] = "SI.No";
                GrdQualityControl.Cols[0].AllowMerging = true;
                GrdQualityControl.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                //GrdQualityControl.Rows.Count = 17;
                //GrdQualityControl.Rows.Count = 3;
               
                TxtInspectedBy.Text = MdlAuto.StrUserName;
                SW.SWRowHeaderNocomp1(GrdQualityControl);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFill()
        {
            //GrdQualityControl.Clear();
            GrdQualityControl.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;

            GrdQualityControl.Rows[0].AllowMerging = true;
            GrdQualityControl.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Rows[1].AllowMerging = true;
            GrdQualityControl.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdQualityControl.Rows[2].AllowMerging = true;
            //GrdQualityControl.Rows[2].StyleNew.TextAlign = TextAlignEnum.LeftCenter;


            //GrdQualityControl.Rows[3].AllowMerging = true;
            //GrdQualityControl.Rows[3].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            //GrdQualityControl.Rows[4].AllowMerging = true;
            //GrdQualityControl.Rows[4].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            //GrdQualityControl.Rows[7].AllowMerging = true;
            //GrdQualityControl.Rows[7].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //GrdQualityControl.Rows[10].AllowMerging = true;
            //GrdQualityControl.Rows[10].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //GrdQualityControl.Rows[11].AllowMerging = true;
            //GrdQualityControl.Rows[11].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //GrdQualityControl.Rows[12].AllowMerging = true;
            //GrdQualityControl.Rows[12].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //GrdQualityControl.Rows[13].AllowMerging = true;
            //GrdQualityControl.Rows[13].StyleNew.TextAlign = TextAlignEnum.LeftCenter;
            //GrdQualityControl.Rows[14].AllowMerging = true;
            //GrdQualityControl.Rows[14].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            //GrdQualityControl.Rows[15].AllowMerging = true;
            //GrdQualityControl.Rows[15].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            //GrdQualityControl.Rows[16].AllowMerging = true;
            //GrdQualityControl.Rows[16].StyleNew.TextAlign = TextAlignEnum.LeftCenter;

            GrdQualityControl.Cols[0].AllowMerging = true;
            GrdQualityControl.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Cols[1].AllowMerging = true;
            GrdQualityControl.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Cols[2].AllowMerging = true;
            GrdQualityControl.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           
            GrdQualityControl.Cols[3].AllowMerging = true;


            GrdQualityControl.Cols[4].AllowMerging = true;
            GrdQualityControl.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            GrdQualityControl.Cols[5].AllowMerging = true;
            GrdQualityControl.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            GrdQualityControl.Cols[6].AllowMerging = true;
            GrdQualityControl.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            GrdQualityControl.Cols[7].AllowMerging = true;
            GrdQualityControl.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Cols[8].AllowMerging = true;
            GrdQualityControl.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Cols[9].AllowMerging = true;
            GrdQualityControl.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdQualityControl.Cols[10].AllowMerging = true;
            //GrdQualityControl.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdQualityControl.Cols[11].AllowMerging = true;
            //GrdQualityControl.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdQualityControl.Cols[12].AllowMerging = true;
            //GrdQualityControl.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdQualityControl.Cols[13].AllowMerging = true;
            //GrdQualityControl.Cols[13].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdQualityControl.Cols[14].AllowMerging = true;
            //GrdQualityControl.Cols[14].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Cols[16].AllowMerging = true;
            GrdQualityControl.Cols[16].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdQualityControl.Cols[17].AllowMerging = true;
            GrdQualityControl.Cols[17].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
           
           
            //GrdQualityControl.AllowMerging = AllowMergingEnum.RestrictCols;

         


            //GrdQualityControl[3, 10] = "Checked Found ok";
            //GrdQualityControl[3, 11] = "Checked Found ok";
            //GrdQualityControl[3, 12] = "Checked Found ok";
            //GrdQualityControl[3, 13] = "Checked Found ok";
            //GrdQualityControl[3, 14] = "Checked Found ok";


            //GrdQualityControl[4, 10] = "Checked Found ok";
            //GrdQualityControl[4, 11] = "Checked Found ok";
            //GrdQualityControl[4, 12] = "Checked Found ok";
            //GrdQualityControl[4, 13] = "Checked Found ok";
            //GrdQualityControl[4, 14] = "Checked Found ok";

            //GrdQualityControl[7, 10] = "Cannot Check Dimension";
            //GrdQualityControl[7, 11] = "Cannot Check Dimension";
            //GrdQualityControl[7, 12] = "Cannot Check Dimension";
            //GrdQualityControl[7, 13] = "Cannot Check Dimension";
            //GrdQualityControl[7, 14] = "Cannot Check Dimension";

            //GrdQualityControl[15, 10] = "Test Report Enclosed";
            //GrdQualityControl[15, 11] = "Test Report Enclosed";
            //GrdQualityControl[15, 12] = "Test Report Enclosed";
            //GrdQualityControl[15, 13] = "Test Report Enclosed";
            //GrdQualityControl[15, 14] = "Test Report Enclosed";

            //GrdQualityControl[16, 10] = "Checked Found ok";
            //GrdQualityControl[16, 11] = "Checked Found ok";
            //GrdQualityControl[16, 12] = "Checked Found ok";
            //GrdQualityControl[16, 13] = "Checked Found ok";
            //GrdQualityControl[16, 14] = "Checked Found ok";
            

            GrdQualityControl[0, 1] = "Drawing Specification with Tolerance";
            GrdQualityControl[1, 1] = "Drawing Specification with Tolerance";

            GrdQualityControl[0, 2] = "Drawing Sheet Ref No";
            GrdQualityControl[1, 2] = "Drawing Sheet Ref No";

            GrdQualityControl[0, 3] = "Criteria";
            GrdQualityControl[0, 4] = "Criteria";
            GrdQualityControl[1, 3] = "Critical";
            GrdQualityControl[1, 4] = "Non Critical";

            GrdQualityControl[0, 5] = "Instrument Used";
            GrdQualityControl[1, 5] = "Instrument Used";

            GrdQualityControl[0, 6] = "Least Count";
            GrdQualityControl[1, 6] = "Least Count";

            GrdQualityControl[0, 7] = "Calibration Status";
            GrdQualityControl[1, 7] = "Calibration Status";

            GrdQualityControl[0, 8] = "Photo - Process";
            GrdQualityControl[1, 8] = "Photo - Process";

            GrdQualityControl[0, 9] = "Vendor SOP No";
            GrdQualityControl[1, 9] = "Vendor SOP No";

            GrdQualityControl[0, 10] = "Actual Value Observation";
            GrdQualityControl[0, 11] = "Actual Value Observation";
            GrdQualityControl[0, 12] = "Actual Value Observation";
            GrdQualityControl[0, 13] = "Actual Value Observation";
            GrdQualityControl[0, 14] = "Actual Value Observation";
         

            GrdQualityControl[1, 10] = "I";
            GrdQualityControl[1, 11] = "II";
            GrdQualityControl[1, 12] = "III";
            GrdQualityControl[1, 13] = "IV";
            GrdQualityControl[1, 14] = "V";

            GrdQualityControl[0, 16] = "Variance";
            GrdQualityControl[1, 16] = "Variance";

            GrdQualityControl[0, 17] = "Remarks";
            GrdQualityControl[1, 17] = "Remarks";
               //GrdQualityControl.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            SW.SWRowHeaderNoComp1(GrdQualityControl);

        }

        private void GrdDetails()
        {
            //GrdQualityControl.Rows.Count = 1;
            //for (int i = 0; i < GrdQualityControl.Rows.Count - 1 ; i++)
            //{
            GrdQualityControl.Rows.Add(15);
            (GrdQualityControl[2, 1]) = "Diameter : 14 +/- 0.3";
            (GrdQualityControl[3, 1]) = "Radius : R1 +/- 0.2";
            (GrdQualityControl[4, 1]) = "Diameter : 12 +/- 0.3";
            (GrdQualityControl[5, 1]) = "Radius : R1 +/- 0.2";
            (GrdQualityControl[6, 1]) = "Diameter : 17 +/- 0.4";
            (GrdQualityControl[7, 1]) = "Diameter : 22 +/- 0.4";
            (GrdQualityControl[8, 1]) = "Diameter : 24 +/- 0.4";
            (GrdQualityControl[9, 1]) = "Diameter : 28 +/- 0.4";
            (GrdQualityControl[10, 1]) = "Diameter : 30 +/- 0.5";
            (GrdQualityControl[11, 1]) = "Dimension : 8 +/- 0.3";
            (GrdQualityControl[12, 1]) = "Dimension : 5 +/- 0.3";
            (GrdQualityControl[13, 1]) = "Dimension : 6 +/- 0.3";
            (GrdQualityControl[14, 1]) = "Dimension : 5 +/- 0.3";
            (GrdQualityControl[15, 1]) = "Material";
            (GrdQualityControl[16, 1]) = "Radius : R4+/-0.2";
            SW.SWRowHeaderNoComp1(GrdQualityControl);
         

        }

        private void FrmQualityControl_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    con.Close();
                    Environment.Exit(0);
                }
                //e.Cancel = true;
                // BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                //SW.SetFunctionalrights("TS", "Process Input");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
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
                    SW.SWCntrlsClear(this);
                    //GrdQualityControl.Rows.Fixed = 2;
                    //GrdQualityControl.Rows.Count = 2;
                    //GrdQualityControl.Rows.Count = 3;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    //AutoGen();
                    TxtLocationCode.Focus();
                    GrdFill();
                    GrdDetails();
                    TxtInspectedBy.Text = MdlAuto.StrUserName;
                    GrdQualityControl.Rows.Count = 2;
                    //GrdQualityControl.Rows.Count = 3;
                    GrdQualityControl.Rows.Add(15);
                    (GrdQualityControl[2, 1]) = "Diameter : 14 +/- 0.3";
                    (GrdQualityControl[3, 1]) = "Radius : R1 +/- 0.2";
                    (GrdQualityControl[4, 1]) = "Diameter : 12 +/- 0.3";
                    (GrdQualityControl[5, 1]) = "Radius : R1 +/- 0.2";
                    (GrdQualityControl[6, 1]) = "Diameter : 17 +/- 0.4";
                    (GrdQualityControl[7, 1]) = "Diameter : 22 +/- 0.4";
                    (GrdQualityControl[8, 1]) = "Diameter : 24 +/- 0.4";
                    (GrdQualityControl[9, 1]) = "Diameter : 28 +/- 0.4";
                    (GrdQualityControl[10, 1]) = "Diameter : 30 +/- 0.5";
                    (GrdQualityControl[11, 1]) = "Dimension : 8 +/- 0.3";
                    (GrdQualityControl[12, 1]) = "Dimension : 5 +/- 0.3";
                    (GrdQualityControl[13, 1]) = "Dimension : 6 +/- 0.3";
                    (GrdQualityControl[14, 1]) = "Dimension : 5 +/- 0.3";
                    (GrdQualityControl[15, 1]) = "Material";
                    (GrdQualityControl[16, 1]) = "Radius : R4+/-0.2";
                    SW.SWRowHeaderNocomp1(GrdQualityControl);

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_QualityControlHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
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

        private void InsertTable(string FlagType)
        {

            int Accepted = 0, Rejected = 0;
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            if (TxtAccepted.Checked == true)
            {
                Accepted = 1;
            }
            if (TxtRejected.Checked == true)
            {
                Rejected = 1;
            }
            DataRow DRow = null;


            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("DrawingSpec", typeof(String)));
            DtData.Columns.Add(new DataColumn("DrawingSheet", typeof(String)));
            DtData.Columns.Add(new DataColumn("Critical", typeof(String)));
            DtData.Columns.Add(new DataColumn("NonCritical", typeof(String)));
            DtData.Columns.Add(new DataColumn("InstrumentUsed", typeof(String)));
            DtData.Columns.Add(new DataColumn("LeastCount", typeof(String)));
            DtData.Columns.Add(new DataColumn("CalibrationStatus", typeof(String)));
            DtData.Columns.Add(new DataColumn("PhotoProcess", typeof(String)));
            DtData.Columns.Add(new DataColumn("VendorSOPNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualValue", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualValue1", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualValue2", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualValue3", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActualValue4", typeof(String)));
            DtData.Columns.Add(new DataColumn("Variance", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
          
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 1; i < GrdQualityControl.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);


                DRow["DrawingSpec"] = Convert.ToString(GrdQualityControl[i + 1, 1]);
                DRow["DrawingSheet"] = Convert.ToString(GrdQualityControl[i + 1, 2]);
                DRow["Critical"] = Convert.ToString(GrdQualityControl[i + 1, 3]);
                DRow["NonCritical"] = Convert.ToString(GrdQualityControl[i + 1, 4]);
                DRow["InstrumentUsed"] = Convert.ToString(GrdQualityControl[i + 1, 5]);
                DRow["LeastCount"] = Convert.ToString(GrdQualityControl[i + 1, 6]);
                DRow["CalibrationStatus"] = Convert.ToString(GrdQualityControl[i + 1, 7]);
                DRow["PhotoProcess"] = Convert.ToString(GrdQualityControl[i + 1, 8]);
                DRow["VendorSOPNo"] = Convert.ToString(GrdQualityControl[i + 1, 9]);
                DRow["ActualValue"] = Convert.ToString(GrdQualityControl[i + 1, 10]);
                DRow["ActualValue1"] = Convert.ToString(GrdQualityControl[i + 1, 11]);
                DRow["ActualValue2"] = Convert.ToString(GrdQualityControl[i + 1, 12]);
                DRow["ActualValue3"] = Convert.ToString(GrdQualityControl[i + 1, 13]);
                DRow["ActualValue4"] = Convert.ToString(GrdQualityControl[i + 1, 14]);
                DRow["Variance"] = Convert.ToString(GrdQualityControl[i + 1, 16]);
                DRow["Remarks"] = Convert.ToString(GrdQualityControl[i + 1, 17]);
               
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;


            }



          

            DtInsert = BL.InsertQualityControl(TxtLocationCode.Text, TmpInc, com.ToString(), TxtPartNo.Text, TxtCustomerCode.Text,TxtDrawingAmend.Text,TxtInvoiceNo.Text,
                TxtInvoiceDt.Text,TxtPlant.Text,TxtDescription.Text,TxtSample.Text,TxtSupplier.Text,TxtEntryDate.Text,TxtReport.Text,TxtMVDNo.Text,TxtSheet.Text,
                TxtAccYear.Text, FlagType, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, TxtRemarks.Text, TxtInspectedBy.Text, TxtVendor.Text, TxtApprovedBy.Text, Accepted,Rejected);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                //GrdQualityControl.Rows.Count = 1;
                //GrdQualityControl.Rows.Count = 16;
              
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                GrdFill();
                GrdDetails();
                GrdQualityControl.Rows.Count = 1;
                TxtInspectedBy.Text = MdlAuto.StrUserName;
                //GrdQualityControl.Clear();
               

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdEditQuality.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectQualityControl("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditQuality.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditQuality[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditQuality[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEditQuality[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                }
            }
            SW.SWRowHeaderNoComp(GrdEditQuality);
        }

        private void TxtEntryNo_TextChanged(object sender, EventArgs e)
        {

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
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (TxtCustomerCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustomerCode.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(GrdQualityControl))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    }
                }
            }
            //}

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditQuality);
        }

        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectQualityControl(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                //TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                TxtCustomerCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                TxtDrawingAmend.Text = DS.Tables[0].Rows[0]["DrawingAmmendLevel"].ToString();
                TxtPlant.Text = DS.Tables[0].Rows[0]["Plant"].ToString();
                TxtInvoiceNo.Text = DS.Tables[0].Rows[0]["InvoiceNo"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["InvoiceDt"]) == "")
                {
                    TxtInvoiceDt.Text = "";
                }
                else
                {
                    TxtInvoiceDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["InvoiceDt"]).ToString("dd/MM/yyyy");
                }
                TxtDescription.Text = DS.Tables[0].Rows[0]["Description"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDt"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDt"]).ToString("dd/MM/yyyy");
                }
                TxtSample.Text = DS.Tables[0].Rows[0]["SampleReceived"].ToString();
                TxtSupplier.Text = DS.Tables[0].Rows[0]["Supplier"].ToString();

                TxtReport.Text = DS.Tables[0].Rows[0]["ReportNo"].ToString();
                TxtMVDNo.Text = DS.Tables[0].Rows[0]["MVDReportNo"].ToString();
                TxtSheet.Text = DS.Tables[0].Rows[0]["Sheet"].ToString();
                TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                TxtInspectedBy.Text = DS.Tables[0].Rows[0]["InspectedBy"].ToString();
                TxtVendor.Text = DS.Tables[0].Rows[0]["VendorMaterial"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                if (DS.Tables[0].Rows[0]["Accepted"].ToString() == "1")
                {
                    TxtAccepted.Checked = true;
                }
                if (DS.Tables[0].Rows[0]["Rejected"].ToString() == "1")
                {
                    TxtRejected.Checked = true;

                }
                
               
            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            GrdQualityControl.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectQualityControl(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    GrdQualityControl.Rows.Add();
                    GrdQualityControl[i + 2, 1] = DS.Tables[0].Rows[i]["DrawingSpec"].ToString();
                    GrdQualityControl[i + 2, 2] = DS.Tables[0].Rows[i]["DrawingSheet"].ToString();
                    GrdQualityControl[i + 2, 3] = DS.Tables[0].Rows[i]["Critical"].ToString();
                    GrdQualityControl[i + 2, 4] = DS.Tables[0].Rows[i]["NonCritical"].ToString();
                    GrdQualityControl[i + 2, 5] = DS.Tables[0].Rows[i]["InstrumentUsed"].ToString();
                    GrdQualityControl[i + 2, 6] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
                    GrdQualityControl[i + 2, 7] = DS.Tables[0].Rows[i]["CalibrationStatus"].ToString();
                    GrdQualityControl[i + 2, 8] = DS.Tables[0].Rows[i]["PhotoProcess"].ToString();
                    GrdQualityControl[i + 2, 9] = DS.Tables[0].Rows[i]["VendorSOPNo"].ToString();
                    GrdQualityControl[i + 2, 10] = DS.Tables[0].Rows[i]["ActualValue"].ToString();
                    GrdQualityControl[i + 2, 11] = DS.Tables[0].Rows[i]["ActualValue1"].ToString();
                    GrdQualityControl[i + 2, 12] = DS.Tables[0].Rows[i]["ActualValue2"].ToString();
                    GrdQualityControl[i + 2, 13] = DS.Tables[0].Rows[i]["ActualValue3"].ToString();
                    GrdQualityControl[i + 2, 14] = DS.Tables[0].Rows[i]["ActualValue4"].ToString();
                    GrdQualityControl[i + 2, 16] = DS.Tables[0].Rows[i]["Variance"].ToString();
                    GrdQualityControl[i + 2, 17] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                   
                   
                }
            }
            SW.SWRowHeaderNocomp1(GrdQualityControl);

        }

        private void FrmQualityControl_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
              
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditQuality.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectQualityControl(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditQuality.Rows.Add();
                            GrdEditQuality[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditQuality[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditQuality[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());

                        }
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

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Part":
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_QualityControlHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDt from Tbl_QualityControlHd ", "Entry", "EntryNo", "EntryDt", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        break;

                    case "Entry":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustomerCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;
                    //case "Customer":
                    //    TxtCustomerCode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                    FrmV.Show(this);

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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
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

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
            //        FrmV.Show(this);

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    int keyCode = (int)Keys.F1;
            //    if ((int)e.KeyCode == keyCode)
            //    {
            //        TxtLocationCode.ReadOnly = true;
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            Callsearch("Customer");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
            //            FrmV.Show(this);
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                    FrmV.Show(this);

                }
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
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

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Entry");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdQualityControl_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdQualityControl.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdQualityControl);
                    SW.SWRowHeaderNocomp1(GrdQualityControl);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdQualityControl);
                SW.SWRowHeaderNocomp1(GrdQualityControl);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdQualityControl, GrdQualityControl.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(GrdQualityControl);
            }
        }

        private void GrdEditQuality_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdEditQuality.MouseRow > 0)
                {
                    int CurrentRow = GrdEditQuality.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditQuality[CurrentRow, 1]) != "" || Convert.ToString(GrdEditQuality[CurrentRow, 1]) != null)
                        {
                            if (GrdEditQuality.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditQuality[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditQuality[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");

                                TbPotential.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdEditQuality.Col = 1;
                                TxtInspectedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdEditQuality.ColSel == 6)
                            {

                                StrAction = "Delete";
                                GrdEditQuality.Col = 1;
                                string SchNo = Convert.ToString(GrdEditQuality[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdEditQuality[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteQualityControl(Convert.ToString(GrdEditQuality[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        if (StrDeleteErrorResult == "547")
                                        {
                                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        }
                                        else if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtEntryNo.Clear();
                                            FillGrid();
                                            GrdQualityControl.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            GrdQualityControl.Rows.Count = 2;
                                            int Row = GrdQualityControl.Row;
                                            TxtInspectedBy.Text = MdlAuto.StrUserName;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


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
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbPotential_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbPotential.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtInspectedBy.Text = MdlAuto.StrUserName;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //  FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                        CodeGen();
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        TxtInspectedBy.Text = MdlAuto.StrUserName;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp1(GrdQualityControl);
        }

        private void label6_Click(object sender, EventArgs e)
        {

        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityControl");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }
    }
}