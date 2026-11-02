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
    public partial class FrmCheckingAidsList : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();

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

        public FrmCheckingAidsList()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmCharacteristicMatrix_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();
                GrdDetails();
                
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
                //SW.SWRowHeaderNocomp1(FlexGrdChecking);
                FlexGrdChecking[0, 0] = "SI.No";
                FlexGrdChecking[1, 0] = "SI.No";
                FlexGrdChecking.Cols[0].AllowMerging = true;
                FlexGrdChecking.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //FlexGrdChecking.Rows.Count = 3;
           
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdDetails()
        {
            //FlexGrdChecking.Rows.Count = 1;
            //for (int i = 0; i < FlexGrdChecking.Rows.Count - 1 ; i++)
            //{
            FlexGrdChecking.Rows.Add(12);
           
            (FlexGrdChecking[2, 0]) = "";
            (FlexGrdChecking[3, 0]) = "1";
            (FlexGrdChecking[4, 0]) = "2";
            (FlexGrdChecking[5, 0]) = "3";
            (FlexGrdChecking[6, 0]) = "4";
            (FlexGrdChecking[7, 0]) = "5";
            (FlexGrdChecking[8, 0]) = "6";
            (FlexGrdChecking[9, 0]) = "7";
            (FlexGrdChecking[10, 0]) = "8";
            (FlexGrdChecking[11, 0]) = "9";
            (FlexGrdChecking[12, 0]) = "";
            (FlexGrdChecking[13, 0]) = "10";
            (FlexGrdChecking[14, 0]) = "11";



            (FlexGrdChecking[2, 1]) = "TESTING EQUIPMENTS";
            (FlexGrdChecking[3, 1]) = "Universal Testing Machine";
            (FlexGrdChecking[4, 1]) = "Rheometer";
            (FlexGrdChecking[5, 1]) = "CompressionTester, AgingTester, OilResistanceTester";
            //(FlexGrdChecking[5, 1]) = "Aging Tester ";
            //(FlexGrdChecking[5, 1]) = "Oil Resistance Tester";
            (FlexGrdChecking[6, 1]) = "Mooney Viscometer";
            (FlexGrdChecking[7, 1]) = "Ozone Tester";
            (FlexGrdChecking[8, 1]) = "Low Temperature Brittleness Tester";
            (FlexGrdChecking[9, 1]) = "Hardness Tester";
            (FlexGrdChecking[10, 1]) = "Hydralic Press";
            (FlexGrdChecking[11, 1]) = "Electronic Densimeter";
           
            (FlexGrdChecking[12, 1]) = "INSPECTION INSTRUMENTS";
            (FlexGrdChecking[13, 1]) = "Digimatic Vernier Caliper";
            (FlexGrdChecking[14, 1]) = "Profile Projector";

            FlexGrdChecking.Rows[2].AllowEditing = false;
            FlexGrdChecking.Rows[12].AllowEditing = false;
           
            C1.Win.C1FlexGrid.CellStyle cs = this.FlexGrdChecking.Styles.Add("myStyle");
            cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
            cs.ForeColor = Color.Blue;
            this.FlexGrdChecking.SetCellStyle(2, 1, "myStyle");
            this.FlexGrdChecking.SetCellStyle(12, 1, "myStyle");
            

        }
        private void FrmCharacteristicMatrix_FormClosing(object sender, FormClosingEventArgs e)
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
                    //FlexGrdChecking.Rows.Fixed = 2;
                  
                    
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    CodeGen();
                    GrdDetails();
                    //AutoGen();
                    TxtLocationCode.Focus();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    FlexGrdChecking.Rows.Count = 2;
                    FlexGrdChecking.Rows.Count = 3;
                    FlexGrdChecking.Rows.Add(12);

                    (FlexGrdChecking[2, 0]) = "";
                    (FlexGrdChecking[3, 0]) = "1";
                    (FlexGrdChecking[4, 0]) = "2";
                    (FlexGrdChecking[5, 0]) = "3";
                    (FlexGrdChecking[6, 0]) = "4";
                    (FlexGrdChecking[7, 0]) = "5";
                    (FlexGrdChecking[8, 0]) = "6";
                    (FlexGrdChecking[9, 0]) = "7";
                    (FlexGrdChecking[10, 0]) = "8";
                    (FlexGrdChecking[11, 0]) = "9";
                    (FlexGrdChecking[12, 0]) = "";
                    (FlexGrdChecking[13, 0]) = "10";
                    (FlexGrdChecking[14, 0]) = "11";



                    (FlexGrdChecking[2, 1]) = "TESTING EQUIPMENTS";
                    (FlexGrdChecking[3, 1]) = "Universal Testing Machine";
                    (FlexGrdChecking[4, 1]) = "Rheometer";
                    (FlexGrdChecking[5, 1]) = "CompressionTester, AgingTester, OilResistanceTester";
                    //(FlexGrdChecking[5, 1]) = "Aging Tester ";
                    //(FlexGrdChecking[5, 1]) = "Oil Resistance Tester";
                    (FlexGrdChecking[6, 1]) = "Mooney Viscometer";
                    (FlexGrdChecking[7, 1]) = "Ozone Tester";
                    (FlexGrdChecking[8, 1]) = "Low Temperature Brittleness Tester";
                    (FlexGrdChecking[9, 1]) = "Hardness Tester";
                    (FlexGrdChecking[10, 1]) = "Hydralic Press";
                    (FlexGrdChecking[11, 1]) = "Electronic Densimeter";

                    (FlexGrdChecking[12, 1]) = "INSPECTION INSTRUMENTS";
                    (FlexGrdChecking[13, 1]) = "Digimatic Vernier Caliper";
                    (FlexGrdChecking[14, 1]) = "Profile Projector";

                    FlexGrdChecking.Rows[2].AllowEditing = false;
                    FlexGrdChecking.Rows[12].AllowEditing = false;

                    C1.Win.C1FlexGrid.CellStyle cs = this.FlexGrdChecking.Styles.Add("myStyle");
                    cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
                    cs.ForeColor = Color.Blue;
                    this.FlexGrdChecking.SetCellStyle(2, 1, "myStyle");
                    this.FlexGrdChecking.SetCellStyle(12, 1, "myStyle");
            
                    SW.SWRowHeaderNocomp1(FlexGrdChecking);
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
                _intIncNo = SW.SWGetMaxCode("Tbl_CheckingAidsHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
           DataTable DtAllocate = new DataTable();

           String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;
            DataRow DRow = null;
            
           
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("Guages", typeof(String)));
            DtData.Columns.Add(new DataColumn("Guages1", typeof(String)));
            DtData.Columns.Add(new DataColumn("CalibrationFreq", typeof(String)));
            DtData.Columns.Add(new DataColumn("DateOfCalibration", typeof(String)));
            DtData.Columns.Add(new DataColumn("NextDueDt", typeof(String)));
            DtData.Columns.Add(new DataColumn("LeastCount", typeof(String)));
            DtData.Columns.Add(new DataColumn("MSA", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            //for (int i = 1; i < FlexGrdChecking.Rows.Count - 1; i++)
            //{
            //    DRow = DtData.NewRow();
            //    DRow["EntryNo"] = Convert.ToString(com);
            //    DRow["Guages"] = Convert.ToString(FlexGrdChecking[i + 1, 1]);
            //    DRow["Guages1"] = Convert.ToString(FlexGrdChecking[i + 1, 2]);
            //    DRow["CalibrationFreq"] = Convert.ToString(FlexGrdChecking[i + 1, 3]);
            //    DRow["DateOfCalibration"] = Convert.ToString(FlexGrdChecking[i + 1, 4]);
            //    DRow["NextDueDt"] = Convert.ToString(FlexGrdChecking[i + 1, 5]);
            //    DRow["LeastCount"] = Convert.ToString(FlexGrdChecking[i + 1, 6]);
            //    DRow["MSA"] = Convert.ToString(FlexGrdChecking[i + 1, 7]);
            //    DRow["Remarks"] = Convert.ToString(FlexGrdChecking[i + 1, 8]);
            //    DRow["SINO"] = Convert.ToInt32(i + 1);

            //    DtData.Rows.Add(DRow);
            //    DtAllocate = DtData;
             
                
           // }
            for (int i = 1; i < FlexGrdChecking.Rows.Count - 1; i++)
            {
                string guageValue = Convert.ToString(FlexGrdChecking[i + 1, 1]).Trim();

                // Skip if Guages column contains category headers
                if (string.IsNullOrEmpty(guageValue)) continue;
                if (guageValue.Equals("TESTING EQUIPMENTS", StringComparison.OrdinalIgnoreCase)) continue;
                if (guageValue.Equals("INSPECTION INSTRUMENTS", StringComparison.OrdinalIgnoreCase)) continue;

                // ✅ Process only valid rows
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Guages"] = guageValue;
                DRow["Guages1"] = Convert.ToString(FlexGrdChecking[i + 1, 2]);
                DRow["CalibrationFreq"] = Convert.ToString(FlexGrdChecking[i + 1, 3]);
                DRow["DateOfCalibration"] = Convert.ToString(FlexGrdChecking[i + 1, 4]);
                DRow["NextDueDt"] = Convert.ToString(FlexGrdChecking[i + 1, 5]);
                DRow["LeastCount"] = Convert.ToString(FlexGrdChecking[i + 1, 6]);
                DRow["MSA"] = Convert.ToString(FlexGrdChecking[i + 1, 7]);
                DRow["Remarks"] = Convert.ToString(FlexGrdChecking[i + 1, 8]);
                DRow["SINO"] = Convert.ToInt32(i + 1);

                DtData.Rows.Add(DRow);
            }

            DtAllocate = DtData;






            DtInsert = BL.InsertCheckingAids(com.ToString(), TxtLocationCode.Text, TxtCustcode.Text, TxtPartNo.Text, TxtRevNo.Text, TxtRevDt.Text,
                       DtAllocate, FlagType, TmpInc, SWOT_MFG.MdlAuto.StrUserName, TxtApprovedBy.Text, TxtPreparedBy.Text, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),txtAccYear.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdChecking.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                GrdFill();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdDetails();
                //FlexGrdChecking.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSCheckList.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectCheckingAids("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSCheckList.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCheckList[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCheckList[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSCheckList[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());
                }
            }
            SW.SWRowHeaderNoComp(GrdSCheckList);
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
                if (TxtCustcode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtCustcode.Focus();
                    return;
                }
                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                else
                {
                    //if (SW.ValidateForm(this))
                       
                    //{
                        if (SW.SWFlxGridValidate(FlexGrdChecking))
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
        }

        private void GrdSCharMatrix_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
         
        }

        public void DisplayHeaderTable(String EntryNo,String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectCheckingAids(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                }
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[0]["PartNo"].ToString());
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtRevNo.Text = DS.Tables[0].Rows[0]["RevNo"].ToString();
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                TxtRevNo.Text = DS.Tables[0].Rows[0]["RevNo"].ToString();

            }
        }

        public void DisplayDtTable(String EntryNo,String FlagType)
        {
            FlexGrdChecking.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectCheckingAids(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row ; i++)
                {
                    FlexGrdChecking.Rows.Add();
                    
                    FlexGrdChecking[i + 2, 1] = DS.Tables[0].Rows[i]["Guages"].ToString();
                    FlexGrdChecking[i + 2, 2] = DS.Tables[0].Rows[i]["Guages1"].ToString();
                    FlexGrdChecking[i + 2, 3] = DS.Tables[0].Rows[i]["CalibrationFreq"].ToString();
                    //FlexGrdChecking[i + 2, 4] = DS.Tables[0].Rows[i]["DateOfCalibration"].ToString();
                    FlexGrdChecking[i + 2, 5] = DS.Tables[0].Rows[i]["NextDueDt"].ToString();
                    FlexGrdChecking[i + 2, 6] = DS.Tables[0].Rows[i]["LeastCount"].ToString();
                    FlexGrdChecking[i + 2, 7] = DS.Tables[0].Rows[i]["MSA"].ToString();
                    FlexGrdChecking[i + 2, 8] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    if (Convert.ToString(FlexGrdChecking[i + 2, 1]) == "TESTING EQUIPMENTS" || Convert.ToString(FlexGrdChecking[i + 2, 1]) == "INSPECTION INSTRUMENTS")
                    {

                        if (DS.Tables[0].Rows[i]["DateOfCalibration"].ToString() == "01/01/1900 12:00:00 AM" || DS.Tables[0].Rows[i]["DateOfCalibration"].ToString() == "" || DS.Tables[0].Rows[i]["DateOfCalibration"].ToString() == "01/01/0001 12:00:00 AM")
                        {
                          FlexGrdChecking[i + 2, 4]= "";
                         
                          }

                    }
                    else
                    {

                         FlexGrdChecking[i + 2, 4] = Convert.ToDateTime(DS.Tables[0].Rows[i]["DateOfCalibration"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(FlexGrdChecking[i + 2, 1]) == "TESTING EQUIPMENTS" || Convert.ToString(FlexGrdChecking[i + 2, 1]) == "INSPECTION INSTRUMENTS")
                    {

                        if (DS.Tables[0].Rows[i]["NextDueDt"].ToString() == "01/01/1900 12:00:00 AM" || DS.Tables[0].Rows[i]["NextDueDt"].ToString() == "" || DS.Tables[0].Rows[i]["NextDueDt"].ToString() == "01/01/0001 12:00:00 AM")
                        {
                            FlexGrdChecking[i + 2, 5] = "";

                        }

                    }
                    else
                    {

                        FlexGrdChecking[i + 2, 5] = Convert.ToDateTime(DS.Tables[0].Rows[i]["NextDueDt"]).ToString("dd/MM/yyyy");
                    }

                }
            }
            SW.SWRowHeaderNocomp1(FlexGrdChecking);


        }

        private void FrmCharacteristicMatrix_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void GrdFill()
        {
            //FlexGrdChecking.Clear();
            FlexGrdChecking.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlexGrdChecking.Rows[0].AllowMerging = true;
            FlexGrdChecking.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Rows[1].AllowMerging = true;
            FlexGrdChecking.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdChecking.Rows[2].AllowMerging = true;
            //FlexGrdChecking.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexGrdChecking.Cols[0].AllowMerging = true;
            FlexGrdChecking.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[1].AllowMerging = true;
            FlexGrdChecking.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[2].AllowMerging = true;
            FlexGrdChecking.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
         
            //FlexGrdChecking.Cols[3].AllowMerging = true;
          
            FlexGrdChecking.Cols[3].AllowMerging = true;
            FlexGrdChecking.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[4].AllowMerging = true;
            FlexGrdChecking.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[5].AllowMerging = true;
            FlexGrdChecking.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[6].AllowMerging = true;
            FlexGrdChecking.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[7].AllowMerging = true;
            FlexGrdChecking.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdChecking.Cols[8].AllowMerging = true;
            FlexGrdChecking.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;


            FlexGrdChecking[0, 0] = "SI.No";
            FlexGrdChecking[1, 0] = "SI.No";
            FlexGrdChecking[0, 1] = "Guages";
            FlexGrdChecking[0, 2] = "Guages";
            FlexGrdChecking[1, 1] = "Description";
            FlexGrdChecking[1, 2] = "No";
            
            FlexGrdChecking[0, 3] = "CalibrationFrequency";
            FlexGrdChecking[1, 3] = "CalibrationFrequency";
            FlexGrdChecking[0, 4] = "DateofCalibration";
            FlexGrdChecking[1, 4] = "DateofCalibration";



            FlexGrdChecking[0, 5] = "NextDueDt";
            FlexGrdChecking[1, 5] = "NextDueDt";
            FlexGrdChecking[0, 6] = "LeastCount";
            FlexGrdChecking[1, 6] = "LeastCount";
            FlexGrdChecking[0, 7] = "MSA";
            FlexGrdChecking[1, 7] = "MSA";
            FlexGrdChecking[0, 8] = "Remarks";

            FlexGrdChecking[1, 8] = "Remarks";

          }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdSCheckList.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectCheckingAids(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSCheckList.Rows.Add();
                            GrdSCheckList[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSCheckList[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSCheckList[i + 1, 3] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());

                        }
                    }
                }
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Part":
                    //    SW.SWComSearch("select distinct PartNo,PartName from Tbl_PartMaster where PartType='Part' ", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Part":
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_CheckingAidsHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Entry":
                        SW.SWComSearch("select distinct EntryNo,EntryDate from Tbl_CheckingAidsHd ", "Entry", "Entryno", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    //case "Part":
                    //    TxtPartNo.Text = FrmView.listvar;
                    //    TxtPartName.Text = FrmView.ListSubVar;
                    //    break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;

                        break;
                    //case "Customer":
                    //    TxtCustcode.Text = FrmView.listvar;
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
                FrmV.ShowDialog(this);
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
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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

        private void TxtCustcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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

        private void TblCtrlTeamFeasb_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlTeamFeasb.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                    FlexGrdChecking.Rows.Fixed = 2;
                    FlexGrdChecking.Rows.Count = 2;
                    FlexGrdChecking.Rows.Count = 3;
                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdFill();
                    GrdDetails();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    SW.SWRowHeaderNocomp1(FlexGrdChecking);
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //  FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                        CodeGen();
                        FlexGrdChecking.Rows.Fixed = 2;
                        FlexGrdChecking.Rows.Count = 2;
                        FlexGrdChecking.Rows.Count = 3;
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdDetails();
                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                        SW.SWRowHeaderNocomp1(FlexGrdChecking);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSCheckList);
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void GrdSCharMatrix_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSCheckList.MouseRow > 0)
                {
                    int CurrentRow = GrdSCheckList.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSCheckList[CurrentRow, 1]) != "" || Convert.ToString(GrdSCheckList[CurrentRow, 1]) != null)
                        {
                            if (GrdSCheckList.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSCheckList[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSCheckList[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");
                                //if (Convert.ToString(FlexGrdChecking[2, 1]) == "TESTING EQUIPMENTS")
                                //{

                                //    FlexGrdChecking[2, 5] = "";
                                //}
                                //else
                                //{
                                //    FlexGrdChecking[2, 4] = "";
                                   
                                //}
                                //Convert.ToString((FlexGrdChecking[2, 5]) == "");

                                //Convert.ToString((FlexGrdChecking[12, 4]) = "");
                                //Convert.ToString((FlexGrdChecking[12, 5]) = "");

                                FlexGrdChecking.Rows[2].AllowEditing = false;
                                FlexGrdChecking.Rows[12].AllowEditing = false;

                                C1.Win.C1FlexGrid.CellStyle cs = this.FlexGrdChecking.Styles.Add("myStyle");
                                cs.Font = new Font("Tahoma", 10, FontStyle.Bold);
                                cs.ForeColor = Color.Blue;
                                this.FlexGrdChecking.SetCellStyle(2, 1, "myStyle");
                                this.FlexGrdChecking.SetCellStyle(12, 1, "myStyle");

                                TblCtrlTeamFeasb.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdSCheckList.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdSCheckList.ColSel == 6)
                            {

                                StrAction = "Delete";
                                GrdSCheckList.Col = 1;
                                string SchNo = Convert.ToString(GrdSCheckList[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSCheckList[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteCheckingAids(Convert.ToString(GrdSCheckList[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdSCheckList.Rows.Count = 1;
                                        GrdSCheckList.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPreparedBy.Text = MdlAuto.StrUserName;
                                            //int Row = FlexGrdChecking.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                       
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

        private void FlexGrdChecking_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdChecking.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdChecking);
                    SW.SWRowHeaderNocomp1(FlexGrdChecking);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdChecking);
                SW.SWRowHeaderNocomp1(FlexGrdChecking);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdChecking, FlexGrdChecking.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FlexGrdChecking);
            }
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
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
            SW.SWRowHeaderNoComp(GrdSCheckList);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            SFill();
        }

        private void SFill()
        {
            GrdSCheckList.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectCheckingAids("", "Get");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSCheckList.Rows.Add();
                    GrdSCheckList[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSCheckList[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSCheckList[i + 1, 3] = SW.SWGet_Name("Itemname", "Tbl_itemhd", "ItemCode", DS.Tables[0].Rows[i]["PartNo"].ToString());

                }
            }
            SW.SWRowHeaderNocomp(GrdSCheckList);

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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

        private void FlexGrdChecking_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdChecking.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdChecking);
                    SW.SWRowHeaderNocomp1(FlexGrdChecking);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdChecking);
                //SW.SWRowHeaderNocomp1(FlexGrdChecking);
            }

            FlexGrdChecking[FlexGrdChecking.Rows.Count - 1, 0] = Convert.ToInt32(FlexGrdChecking[FlexGrdChecking.Rows.Count - 2, 0]) + 1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdChecking, FlexGrdChecking.Cols.Count, 13);
                FlexGrdChecking[FlexGrdChecking.Rows.Count - 1, 0] = Convert.ToInt32(FlexGrdChecking[FlexGrdChecking.Rows.Count - 2, 0]) + 1;
                //SW.SWRowHeaderNocomp1(FlexGrdChecking);
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Entry");
                        FrmView fv = new FrmView(this, "CheckingList");
                        fv.Show(this);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdChecking_LeaveCell(object sender, EventArgs e)
        {
            //FlexGrdChecking.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Custom;
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CheckingList");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }
    }
}