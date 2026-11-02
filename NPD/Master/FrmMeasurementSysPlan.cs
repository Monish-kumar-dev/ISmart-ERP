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
    public partial class FrmMeasurementSysPlan : Form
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

        public FrmMeasurementSysPlan()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmMeasurementSysPlan_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
               
                TxtLocationCode.Focus();
                FlexGrdAnalysis[0, 0] = "SI.No";
                FlexGrdAnalysis[1, 0] = "SI.No";
                FlexGrdAnalysis.Cols[0].AllowMerging = true;
                FlexGrdAnalysis.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                FlexGrdAnalysis.Rows.Count = 2;
                FlexGrdAnalysis.Rows.Count = 3;
                SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMeasurementSysPlan_FormClosing(object sender, FormClosingEventArgs e)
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
                    FlexGrdAnalysis.Rows.Fixed = 2;
                    FlexGrdAnalysis.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    //AutoGen();
                    TxtLocationCode.Focus();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                }
                SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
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
                _intIncNo = SW.SWGetMaxCode("Tbl_AnalysisPlanHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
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
            DtData.Columns.Add(new DataColumn("Characteristics", typeof(String)));
            DtData.Columns.Add(new DataColumn("Instrument", typeof(String)));
            DtData.Columns.Add(new DataColumn("CodeNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("LC", typeof(String)));
            DtData.Columns.Add(new DataColumn("Appraiser", typeof(String)));
            DtData.Columns.Add(new DataColumn("MSAPlanDate1", typeof(String)));
            DtData.Columns.Add(new DataColumn("MSAPlanDate2", typeof(String)));
            DtData.Columns.Add(new DataColumn("MSAPlanDate3", typeof(String)));
            DtData.Columns.Add(new DataColumn("MSAPlanDate4", typeof(String)));
            DtData.Columns.Add(new DataColumn("MSAPlanDate5", typeof(String)));

            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 1; i < FlexGrdAnalysis.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);


                DRow["Characteristics"] = Convert.ToString(FlexGrdAnalysis[i + 1, 1]);
                DRow["Instrument"] = Convert.ToString(FlexGrdAnalysis[i + 1, 2]);
                DRow["CodeNo"] = Convert.ToString(FlexGrdAnalysis[i + 1, 3]);

                DRow["LC"] = Convert.ToString(FlexGrdAnalysis[i + 1, 4]);
                DRow["Appraiser"] = Convert.ToString(FlexGrdAnalysis[i + 1, 5]);
                DRow["MSAPlanDate1"] = Convert.ToString(FlexGrdAnalysis[i + 1, 6]);
                DRow["MSAPlanDate2"] = Convert.ToString(FlexGrdAnalysis[i + 1, 7]);
                DRow["MSAPlanDate3"] = Convert.ToString(FlexGrdAnalysis[i + 1, 8]);
                DRow["MSAPlanDate4"] = Convert.ToString(FlexGrdAnalysis[i + 1, 9]);
                DRow["MSAPlanDate5"] = Convert.ToString(FlexGrdAnalysis[i + 1, 10]);


                DtData.Rows.Add(DRow);
                DtAllocate = DtData;


            }





            DtInsert = BL.InsertAnalysisPlan(com.ToString(), txtAccYear.Text, TxtEntryDate.Text, TxtCustcode.Text, TxtPartNo.Text, TxtPartName.Text,
                       DtAllocate, FlagType, TmpInc, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, TxtPreparedBy.Text,TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdAnalysis.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();
                //FlexGrdAnalysis.Clear();
                FlexGrdAnalysis.Rows.Count = 1;
                FlexGrdAnalysis.Rows.Count = 2;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdSAnalysisPlan.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectAnalysisPlan("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSAnalysisPlan.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSAnalysisPlan[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSAnalysisPlan[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSAnalysisPlan[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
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
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWFlxGridValidate(FlexGrdAnalysis))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
            SW.SWRowHeaderNoComp1(GrdSAnalysisPlan);
        }

        private void GrdSAnalysisPlan_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            //try
            //{
            //    if (Convert.ToString(GrdSAnalysisPlan.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSAnalysisPlan.CurrentCell.ColumnIndex == 3)
            //        {

            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = (Convert.ToString(GrdSAnalysisPlan.CurrentRow.Cells[0].Value));
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
            //            //TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdSAnalysisPlan.CurrentRow.Cells[0].Value), "SelectHd");
            //            DisplayDtTable(Convert.ToString(GrdSAnalysisPlan.CurrentRow.Cells[0].Value), "SelectDt");

            //            TblCtrlTeamFeasb.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSAnalysisPlan.CurrentCell.ColumnIndex == 4)
            //        {
            //            //FrmProcessInput_Activated("", e);
            //            //if (MdlAuto.StrDelete == "0")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeleteAnalysisPlan(Convert.ToString(GrdSAnalysisPlan.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSEntryNo.Clear();
            //                    FillGrid();
            //                }
            //                else
            //                {
            //                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        public void DisplayHeaderTable(String EntryNo, String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectAnalysisPlan(EntryNo, "SelectHd");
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
                //  TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Tables[0].Rows[0]["CustomerCode"].ToString());
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
             try
            {
                FlexGrdAnalysis.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectAnalysisPlan(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    FlexGrdAnalysis.Rows.Add();
                    FlexGrdAnalysis[i + 2, 1] = DS.Tables[0].Rows[i]["Characteristics"].ToString();
                    FlexGrdAnalysis[i + 2, 2] = DS.Tables[0].Rows[i]["Instrument"].ToString();
                    FlexGrdAnalysis[i + 2, 3] = DS.Tables[0].Rows[i]["CodeNo"].ToString();
                    FlexGrdAnalysis[i + 2, 4] = DS.Tables[0].Rows[i]["LC"].ToString();
                    FlexGrdAnalysis[i + 2, 5] = DS.Tables[0].Rows[i]["Appraiser"].ToString();
                    FlexGrdAnalysis[i + 2, 6] = DS.Tables[0].Rows[i]["MSAPlanDate1"].ToString();
                    FlexGrdAnalysis[i + 2, 7] = DS.Tables[0].Rows[i]["MSAPlanDate2"].ToString();
                    FlexGrdAnalysis[i + 2, 8] = DS.Tables[0].Rows[i]["MSAPlanDate3"].ToString();
                    FlexGrdAnalysis[i + 2, 9] = DS.Tables[0].Rows[i]["MSAPlanDate4"].ToString();
                    FlexGrdAnalysis[i + 2, 10] = DS.Tables[0].Rows[i]["MSAPlanDate5"].ToString();

                }
            }
            }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
        }

        private void FrmMeasurementSysPlan_Activated(object sender, EventArgs e)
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
            //FlexGrdMatrix.Clear();
            FlexGrdAnalysis.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            FlexGrdAnalysis.Rows[0].AllowMerging = true;
            FlexGrdAnalysis.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Rows[1].AllowMerging = true;
            FlexGrdAnalysis.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Rows[2].AllowMerging = true;
            FlexGrdAnalysis.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            FlexGrdAnalysis.Cols[0].AllowMerging = true;
            FlexGrdAnalysis.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Cols[1].AllowMerging = true;
            FlexGrdAnalysis.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Cols[2].AllowMerging = true;
            FlexGrdAnalysis.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Rows[0].AllowMerging = true;
            FlexGrdAnalysis.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Cols[3].AllowMerging = true;

            FlexGrdAnalysis.Cols[3].AllowMerging = true;
            FlexGrdAnalysis.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Cols[4].AllowMerging = true;
            FlexGrdAnalysis.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexGrdAnalysis.Cols[5].AllowMerging = true;
            FlexGrdAnalysis.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdAnalysis.Cols[6].AllowMerging = true;
            //FlexGrdAnalysis.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdAnalysis.Cols[7].AllowMerging = true;
            //FlexGrdAnalysis.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdAnalysis.Cols[8].AllowMerging = true;
            //FlexGrdAnalysis.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdAnalysis.Cols[9].AllowMerging = true;
            //FlexGrdAnalysis.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexGrdAnalysis.Cols[10].AllowMerging = true;
            //FlexGrdAnalysis.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            FlexGrdAnalysis[0, 0] = "SI.No";
            FlexGrdAnalysis[1, 0] = "SI.No";
            FlexGrdAnalysis[0, 1] = "Characteristics";
            FlexGrdAnalysis[1, 1] = "Characteristics";
            FlexGrdAnalysis[0, 2] = "Instrument";
            FlexGrdAnalysis[1, 2] = "Instrument";
            FlexGrdAnalysis[0, 3] = "CodeNo";
            FlexGrdAnalysis[1, 3] = "CodeNo";
            FlexGrdAnalysis[0, 4] = "LC";
            FlexGrdAnalysis[1, 4] = "LC";
            FlexGrdAnalysis[0, 5] = "Appraiser";
            FlexGrdAnalysis[1, 5] = "Appraiser";




            FlexGrdAnalysis[0, 6] = "MSAPlanDate";
            FlexGrdAnalysis[0, 7] = "MSAPlanDate";
            FlexGrdAnalysis[0, 8] = "MSAPlanDate";
            FlexGrdAnalysis[0, 9] = "MSAPlanDate";
            FlexGrdAnalysis[0, 10] = "MSAPlanDate";
            

            FlexGrdAnalysis[1, 6] = "R&R Study";

            FlexGrdAnalysis[1, 7] = "Bias";

            FlexGrdAnalysis[1, 8] = "Stability";

            FlexGrdAnalysis[1, 9] = "Linearity";

            FlexGrdAnalysis[1, 10] = "Attribute Study";


        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    GrdSAnalysisPlan.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectCharMatrix(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSAnalysisPlan.Rows.Add();
                            GrdSAnalysisPlan[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSAnalysisPlan[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSAnalysisPlan[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();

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
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_AnalysisPlanHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct Entryno,PartNo from Tbl_CharMatrixHd ", "Entry", "Entryno", "PartNo", this, "", "Entry No", "Part No", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Customer":
                    //    SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Instrument":
                        SW.SWComSearch("select InstrumentCode,InstrumentName from ViewInstrumentVsGauge", "Instrument", "InstrumentCode", "InstrumentName", this, "", "Instrument Code", "Instrument Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;
                        break;
                    case "ApprovedBy":
                        //FlexGrdNet.Rows.Add();
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;
                    //case "Customer":
                    //    TxtCustcode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "Instrument":
                        int selectedRow1 = FlexGrdAnalysis.Row;
                        FlexGrdAnalysis[selectedRow1, 2] = FrmView.ListSubVar;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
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
                    }
                }
                SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp1(GrdSAnalysisPlan);
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Entry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                FrmV.ShowDialog(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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

        private void FlexGrdAnalysis_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (FlexGrdAnalysis.ColSel == 2)
                {
                    Callsearch("Instrument");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdAnalysis.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdAnalysis);
                    SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(FlexGrdAnalysis);
                SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdAnalysis, FlexGrdAnalysis.Cols.Count, 13);
                SW.SWRowHeaderNocomp1(FlexGrdAnalysis);
            }
        }

        private void TxtCustcode_TextChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //GrdLensIssue.Rows.Clear();
                //DataTable DS = new DataTable();
                //DS = BL.SelectLensCollectionPacking("", "FillWoNo", TxtCustCode.Text);
                //int row = DS.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i < row; i++)
                //    {
                //        GrdLensIssue.Rows.Add();
                //        GrdLensIssue.Rows[i].Cells[1].Value = DS.Rows[i]["WoNo"].ToString();
                //        GrdLensIssue.Rows[i].Cells[2].Value = Convert.ToDateTime(DS.Rows[i]["WoDate"]).ToString("dd/MM/yyyy");
                //        GrdLensIssue.Rows[i].Cells[3].Value = SW.SWGet_Name("CustPoNo", "Tbl_CustPo1Hd", "WoNo", DS.Rows[i]["WoNo"].ToString());
                //        GrdLensIssue.Rows[i].Cells[4].Value = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "Tbl_CustPo1Hd", "WoNo", DS.Rows[i]["WoNo"].ToString())).ToString("dd/MM/yyyy");
                //        GrdLensIssue.Rows[i].Cells[5].Value = DS.Rows[i]["PartNo"].ToString();
                //        GrdLensIssue.Rows[i].Cells[6].Value = DS.Rows[i]["ItemName"].ToString();
                //        GrdLensIssue.Rows[i].Cells[7].Value = DS.Rows[i]["CustProdCode"].ToString();
                //        GrdLensIssue.Rows[i].Cells[8].Value = DS.Rows[i]["BrandCode"].ToString();
                //        GrdLensIssue.Rows[i].Cells[9].Value = SW.SWGet_Name("BrandName", "Tbl_BrandMaster", "BrandCode", DS.Rows[i]["BrandCode"].ToString());
                //        GrdLensIssue.Rows[i].Cells[10].Value = Convert.ToDouble(DS.Rows[i]["Power"]).ToString();
                //        GrdLensIssue.Rows[i].Cells[11].Value = DS.Rows[i]["Qty"].ToString(); //SW.SWGet_NameTwo("Qty", "Tbl_CustPo1Dt", "WoNo", DS.Tables[0].Rows[i]["WoNo"].ToString(), "PartNo", DS.Tables[0].Rows[i]["ProductCode"].ToString());//Convert.ToDouble(DS.Tables[0].Rows[i]["Qty"]).ToString();
                //    }
                //}
                SW.SWRowHeaderNoComp1(FlexGrdAnalysis);
            }
        }

        private void GrdSAnalysisPlan_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSAnalysisPlan.MouseRow > 0)
                {
                    int CurrentRow = GrdSAnalysisPlan.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]) != "" || Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]) != null)
                        {
                            if (GrdSAnalysisPlan.ColSel == 5)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");

                                TblCtrlTeamFeasb.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                                FlexGrdAnalysis.Col = 1;
                            }
                            else if (GrdSAnalysisPlan.ColSel == 6)
                            {

                                StrAction = "Delete";
                                GrdSAnalysisPlan.Col = 1;
                                string SchNo = Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteAnalysisPlan(Convert.ToString(GrdSAnalysisPlan[CurrentRow, 1]), "Delete");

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
                                            FlexGrdAnalysis.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            FlexGrdAnalysis.Rows.Count = 2;
                                            int Row = FlexGrdAnalysis.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                            TxtPreparedBy.Text = MdlAuto.StrUserName;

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

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdAnalysis_Click(object sender, EventArgs e)
        {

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                        FrmV.Show(this);
                    }
                }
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                        FrmV.Show(this);
                    }
                }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                        FrmV.Show(this);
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

                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void FlexGrdAnalysis_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdAnalysis.Row;

            if (FlexGrdAnalysis.ColSel == 2)
            {
                Callsearch("Instrument");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "AnalysisPlan");
                FrmV.Show(this);
            }
        }

    }
}