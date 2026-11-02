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
    public partial class FrmFMEA : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable DtData = new DataTable();
        DataTable Data1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DataAllocate1 = new DataTable();
        DataRow DRow;
        String StrAction, RProcessNo;
        DataTable DtAllocate1 = new DataTable();
        DataTable dt = new DataTable();
        int _intIncNo;
        String TmpInc;
        DataRow DRow1;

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
         public FrmFMEA()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPrepared.Text = MdlAuto.StrUserName;
            GrdFailMode.CellChanged += GrdFailMode_CellChanged;

        }


        private void FrmFMEA_Load(object sender, EventArgs e)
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
                SW.SWRowHeaderNocomp1(GrdFailMode);
                GrdFailMode[0, 0] = "SI.No";
                GrdFailMode[1, 0] = "SI.No";
                GrdFailMode.Cols[0].AllowMerging = true;
                GrdFailMode.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdFailMode.Rows.Count = 3;
                TxtPrepared.Text = MdlAuto.StrUserName;
                FGrdEFMEA.Rows.Count = 1;
                FGrdEFMEA.Rows.Count = 2;

                DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PotentialEffects", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PotentialReason", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Severity", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Class", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Occurence", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ControlPrevention", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ControlDetection", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Detectability", typeof(string)));
                DtData1.Columns.Add(new DataColumn("InnPartNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("InnPartName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ProcessStep", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Requirement", typeof(string)));

                DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Process", typeof(string)));
               


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void GrdFill()
        //{
        //    GrdFailMode.Clear();
        //    GrdFailMode.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
        //    GrdFailMode.Rows[1].AllowMerging = true;
        //    GrdFailMode.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Rows[2].AllowMerging = true;
        //    GrdFailMode.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        //    GrdFailMode.Cols[0].AllowMerging = true;
        //    GrdFailMode.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[1].AllowMerging = true;
        //    GrdFailMode.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[2].AllowMerging = true;
        //    GrdFailMode.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Rows[0].AllowMerging = true;
        //    GrdFailMode.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[3].AllowMerging = true;

        //    GrdFailMode.Cols[3].AllowMerging = true;
        //    GrdFailMode.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[4].AllowMerging = true;
        //    GrdFailMode.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[5].AllowMerging = true;
        //    GrdFailMode.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[6].AllowMerging = true;
        //    GrdFailMode.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[7].AllowMerging = true;
        //    GrdFailMode.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[8].AllowMerging = true;
        //    GrdFailMode.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



        //    GrdFailMode[0, 0] = "SINo";
        //    GrdFailMode[1, 0] = "SINo";
        //    GrdFailMode[0, 1] = "ProcessStep/Function";
        //    GrdFailMode[1, 1] = "ProcessStep/Function";
        //    GrdFailMode[0, 2] = "Requirements";
        //    GrdFailMode[1, 2] = "Requirements";
        //    GrdFailMode[0, 3] = "PotentialFailMode";
        //    GrdFailMode[1, 3] = "PotentialFailMode";
        //    GrdFailMode[0, 4] = "PotentialEffects";
        //    GrdFailMode[1, 4] = "PotentialEffects";
        //    GrdFailMode[0, 5] = "Sev";
        //    GrdFailMode[1, 5] = "Sev";
        //    GrdFailMode[0, 6] = "Class";
        //    GrdFailMode[1, 6] = "Class";
        //    GrdFailMode[0, 7] = "PotentialCauses";
        //    GrdFailMode[1, 7] = "PotentialCauses";
        //    GrdFailMode[0, 8] = "Occur";
        //    GrdFailMode[1, 8] = "Occur";
        //    GrdFailMode[0, 9] = "ControlPrevention";
        //    GrdFailMode[1, 9] = "ControlPrevention";
        //    GrdFailMode[0, 10] = "ControlDetection";
        //    GrdFailMode[1, 10] = "ControlDetection";
        //    GrdFailMode[0, 11] = "Detectability";
        //    GrdFailMode[1, 11] = "Detectability";
        //    GrdFailMode[0, 12] = "RPN";
        //    GrdFailMode[1, 12] = "RPN";
        //    GrdFailMode[0, 13] = "RecomAction";
        //    GrdFailMode[1, 13] = "RecomAction";
        //    GrdFailMode[0, 14] = "TargetCompDt";
        //    GrdFailMode[1, 14] = "TargetCompDt";


        //    GrdFailMode[0, 15] = "ActionResults1";
        //    GrdFailMode[0, 16] = "ActionResults2";
        //    GrdFailMode[0, 17] = "ActionResults3";
        //    GrdFailMode[0, 18] = "ActionResults4";
        //    GrdFailMode[0, 19] = "ActionResults5";
           

        //    GrdFailMode[1, 15] = "Action Taken";

        //    GrdFailMode[1, 16] = "S";

        //    GrdFailMode[1, 17] = "O";

        //    GrdFailMode[1, 18] = "D";

        //    GrdFailMode[1, 19] = "RPN";
        //}

        private void FrmFMEA_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("NPD", "Potential Failure Mode and Effect Analysis");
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
                    GrdFailMode.Rows.Fixed = 2;
                    GrdFailMode.Rows.Count = 2;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    FillGrid();
                    //AutoGen();
                    TxtLocationCode.Focus();
                    //GrdFill();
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
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDProcessFMEAHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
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


            if (StrAction == "Save")
            {
                CodeGen();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;


            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProcessNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("ProcessStep", typeof(String)));
            DtData.Columns.Add(new DataColumn("MCDescription", typeof(String)));
            DtData.Columns.Add(new DataColumn("Requirement", typeof(String)));
            DtData.Columns.Add(new DataColumn("PotentialFailMode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PotentialEffect", typeof(String)));
            DtData.Columns.Add(new DataColumn("Sev", typeof(String)));
            DtData.Columns.Add(new DataColumn("Class", typeof(String)));
            DtData.Columns.Add(new DataColumn("PotentialCause", typeof(String)));
            DtData.Columns.Add(new DataColumn("Occur", typeof(String)));
            DtData.Columns.Add(new DataColumn("ControlPrevention", typeof(String)));
            DtData.Columns.Add(new DataColumn("ControlDetection", typeof(String)));
            DtData.Columns.Add(new DataColumn("Detec", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rpn", typeof(String)));
            DtData.Columns.Add(new DataColumn("RecommendedAction", typeof(String)));
            DtData.Columns.Add(new DataColumn("TargetCompDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Responsibility", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActionResults1", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActionResults2", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActionResults3", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActionResults4", typeof(String)));
            DtData.Columns.Add(new DataColumn("ActionResults5", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 1; i < GrdFailMode.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["ProcessNo"] = Convert.ToString(GrdFailMode[i + 1, 1]);
                DRow["ProcessStep"] = Convert.ToString(GrdFailMode[i+1, 2]);
                DRow["MCDescription"] = Convert.ToString(GrdFailMode[i + 1, 3]);
                DRow["Requirement"] = Convert.ToString(GrdFailMode[i+1, 4]);
                DRow["PotentialFailMode"] = Convert.ToString(GrdFailMode[i+1, 5]);
                DRow["PotentialEffect"] = Convert.ToString(GrdFailMode[i+1, 6]);
                DRow["Sev"] = Convert.ToString(GrdFailMode[i+1, 7]);
                DRow["Class"] = Convert.ToString(GrdFailMode[i+1, 8]);
                DRow["PotentialCause"] = Convert.ToString(GrdFailMode[i+1, 9]);
                DRow["Occur"] = Convert.ToString(GrdFailMode[i+1, 10]);
                DRow["ControlPrevention"] = Convert.ToString(GrdFailMode[i+1, 11]);
                DRow["ControlDetection"] = Convert.ToString(GrdFailMode[i+1, 12]);
                DRow["Detec"] = Convert.ToString(GrdFailMode[i+1, 13]);
                DRow["Rpn"] = Convert.ToString(GrdFailMode[i+1, 14]);
                DRow["RecommendedAction"] = Convert.ToString(GrdFailMode[i+1, 15]);
                DRow["TargetCompDate"] = Convert.ToString(GrdFailMode[i+1, 16]);
                DRow["Responsibility"] = Convert.ToString(GrdFailMode[i + 1, 17]);
                DRow["ActionResults1"] = Convert.ToString(GrdFailMode[i+1, 18]);
                DRow["ActionResults2"] = Convert.ToString(GrdFailMode[i+1, 19]);
                DRow["ActionResults3"] = Convert.ToString(GrdFailMode[i+1, 20]);
                DRow["ActionResults4"] = Convert.ToString(GrdFailMode[i+1, 21]);
                DRow["ActionResults5"] = Convert.ToString(GrdFailMode[i+1, 22]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
           
               
            }



            DtAllocate1 = DtData1;

            DtInsert = BL.NPDProcessFMEA(com.ToString(), TmpInc, TxtAccYear.Text, TxtEntryDate.Text, TxtPartNo.Text, TxtPartName.Text, TxtCoreTeam.Text,
                       TxtProcessRes.Text, TxtPreparedBy.Text, TxtKeyDate.Text, TxtFMEARev.Text, TxtDocRefNo.Text, TxtRevNo.Text, TxtRevDate.Text,TxtDateOrig.Text,
                       TxtFEMANo.Text, SWOT_MFG.MdlAuto.StrUserName, FlagType, DtAllocate, TxtLocationCode.Text, TxtCustomerName.Text, TxtApproved.Text, TxtPrepared.Text,DtAllocate1);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdFailMode.Rows.Count = 1;
                GrdFailMode.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                //GrdFill();
                //GrdFailMode.Clear();
                TxtPrepared.Text = MdlAuto.StrUserName;

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            GrdEditPotential.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessFMEA("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditPotential.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditPotential[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEditPotential[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEditPotential[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdEditPotential);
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
                if (TxtFEMANo.Text == "")
                {
                    MessageBox.Show("FMEANo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtFEMANo.Focus();
                    return;
                }
                
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                        if (SW.SWFlxGridValidate(GrdFailMode))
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
                TxtPreparedBy.Text = MdlAuto.StrUserName;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditPotential);
        }

        private void GrdEditPotential_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdEditPotential.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdEditPotential.CurrentCell.ColumnIndex == 3)
            //        {

            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = (Convert.ToString(GrdEditPotential.CurrentRow.Cells[0].Value));
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
            //            //TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdEditPotential.CurrentRow.Cells[0].Value), "SelectHd");
            //            DisplayDtTable(Convert.ToString(GrdEditPotential.CurrentRow.Cells[0].Value), "SelectDt");

            //            TbPotential.SelectedTab = Add;
            //            GrdFill();
            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdEditPotential.CurrentCell.ColumnIndex == 4)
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
            //                DeleteDtData = BL.DeleteNPDProcessFMEA(Convert.ToString(GrdEditPotential.CurrentRow.Cells[0].Value), "Delete");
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

        public void DisplayHeaderTable(String EntryNo,String FlagType)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessFMEA(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtCustomerName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                TxtProcessRes.Text = DS.Tables[0].Rows[0]["ProcessRes"].ToString();
                TxtCoreTeam.Text = DS.Tables[0].Rows[0]["CoreTeam"].ToString();
                TxtPreparedBy.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["KeyDate"]) == "")
                {
                    TxtKeyDate.Text = "";
                }
                else
                {
                    TxtKeyDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["KeyDate"]).ToString("dd/MM/yyyy");
                }
                TxtFMEARev.Text = DS.Tables[0].Rows[0]["FMEARev"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["DateOrig"]) == "")
                {
                    TxtDateOrig.Text = "";
                }
                else
                {
                    TxtDateOrig.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["DateOrig"]).ToString("dd/MM/yyyy");
                }
                TxtFEMANo.Text = DS.Tables[0].Rows[0]["FEMANo"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["RevDate"]) == "")
                {
                    TxtRevDate.Text = "";
                }
                else
                {
                    TxtRevDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["RevDate"]).ToString("dd/MM/yyyy");
                }
                TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtDocRefNo.Text = DS.Tables[0].Rows[0]["DocRefNo"].ToString();
                TxtRevNo.Text = DS.Tables[0].Rows[0]["RevNo"].ToString();
                TxtPrepared.Text = DS.Tables[0].Rows[0]["Prepared"].ToString();
                TxtApproved.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
               
            }
        }

        public void DisplayDtTable(String EntryNo, String FlagType)
        {
            GrdFailMode.Rows.Count = 2;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessFMEA(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    GrdFailMode.Rows.Add();
                    GrdFailMode[i + 2, 1] = DS.Tables[0].Rows[i]["ProcessNo"].ToString();
                    GrdFailMode[i + 2, 2] = DS.Tables[0].Rows[i]["ProcessStep"].ToString();
                    GrdFailMode[i + 2, 3] = DS.Tables[0].Rows[i]["MCDescription"].ToString();
                    GrdFailMode[i + 2, 4] = DS.Tables[0].Rows[i]["Requirement"].ToString();
                    GrdFailMode[i + 2, 5] = DS.Tables[0].Rows[i]["PotentialFailMode"].ToString();
                    GrdFailMode[i + 2, 6] = "click";
                    GrdFailMode[i + 2, 7] = DS.Tables[0].Rows[i]["Sev"].ToString();
                    //GrdFailMode[i + 2, 6] = DS.Tables[0].Rows[i]["Class"].ToString();
                    GrdFailMode[i + 2, 9] = DS.Tables[0].Rows[i]["PotentialCause"].ToString();
                    GrdFailMode[i + 2, 10] = DS.Tables[0].Rows[i]["Occur"].ToString();
                    //GrdFailMode[i + 2, 9] = DS.Tables[0].Rows[i]["ControlPrevention"].ToString();
                    //GrdFailMode[i + 2, 10] = DS.Tables[0].Rows[i]["ControlDetection"].ToString();
                    GrdFailMode[i + 2, 13] = DS.Tables[0].Rows[i]["Detec"].ToString();
                    GrdFailMode[i + 2, 14] = DS.Tables[0].Rows[i]["Rpn"].ToString();
                    GrdFailMode[i + 2, 15] = DS.Tables[0].Rows[i]["RecommendedAction"].ToString();
                    if (DS.Tables[0].Rows[i]["TargetCompDate"].ToString() != "")
                        GrdFailMode[i + 2, 16] = Convert.ToDateTime(DS.Tables[0].Rows[i]["TargetCompDate"]).ToString("dd/MM/yyyy");

                    GrdFailMode[i + 2, 17] = DS.Tables[0].Rows[i]["Responsibility"].ToString();
                    GrdFailMode[i + 2, 18] = DS.Tables[0].Rows[i]["ActionResults1"].ToString();
                    GrdFailMode[i + 2, 19] = DS.Tables[0].Rows[i]["ActionResults2"].ToString();
                    GrdFailMode[i + 2, 20] = DS.Tables[0].Rows[i]["ActionResults3"].ToString();
                    GrdFailMode[i + 2, 21] = DS.Tables[0].Rows[i]["ActionResults4"].ToString();
                    GrdFailMode[i + 2, 22] = DS.Tables[0].Rows[i]["ActionResults5"].ToString();
                    
                }
            }
            SW.SWRowHeaderNocomp1(GrdFailMode);
            
        }


        public void DisplayDtTable1(String EntryNo,String FlagType)
        {
         
            try
            {

                DtData1 = BL.SelectNPDProcessFMEATable(EntryNo, "SelectFMEA");
                

            }
               
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmFMEA_Activated(object sender, EventArgs e)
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

        //private void GrdFill()
        //{
        //    //GrdFailMode.Clear();
        //    GrdFailMode.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
        //    GrdFailMode.Rows[0].AllowMerging = true;
        //    GrdFailMode.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Rows[1].AllowMerging = true;
        //    GrdFailMode.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    //GrdFailMode.Rows[2].AllowMerging = true;
        //    //GrdFailMode.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        //    GrdFailMode.Cols[0].AllowMerging = true;
        //    GrdFailMode.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[1].AllowMerging = true;
        //    GrdFailMode.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[2].AllowMerging = true;
        //    GrdFailMode.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            
        //    GrdFailMode.Cols[3].AllowMerging = true;

        //    GrdFailMode.Cols[3].AllowMerging = true;
        //    GrdFailMode.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[4].AllowMerging = true;

        //    GrdFailMode.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[5].AllowMerging = true;
        //    GrdFailMode.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[6].AllowMerging = true;
        //    GrdFailMode.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[7].AllowMerging = true;
        //    GrdFailMode.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[8].AllowMerging = true;
        //    GrdFailMode.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[9].AllowMerging = true;
        //    GrdFailMode.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[10].AllowMerging = true;
        //    GrdFailMode.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[11].AllowMerging = true;
        //    GrdFailMode.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[12].AllowMerging = true;
        //    GrdFailMode.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[13].AllowMerging = true;
        //    GrdFailMode.Cols[13].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[14].AllowMerging = true;
        //    GrdFailMode.Cols[14].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    GrdFailMode.Cols[15].AllowMerging = true;
        //    GrdFailMode.Cols[15].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    //GrdFailMode.Cols[16].AllowMerging = true;
        //    //GrdFailMode.Cols[16].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    //GrdFailMode.Cols[17].AllowMerging = true;
        //    //GrdFailMode.Cols[17].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    //GrdFailMode.Cols[18].AllowMerging = true;
        //    //GrdFailMode.Cols[18].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        //    //GrdFailMode.Cols[19].AllowMerging = true;
        //    //GrdFailMode.Cols[19].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
         



        //    GrdFailMode[0, 0] = "SI.No";
        //    GrdFailMode[1, 0] = "SI.No";
        //    GrdFailMode[0, 1] = "ProcessStep";
        //    GrdFailMode[1, 1] = "ProcessStep";
        //    GrdFailMode[0, 2] = "M/CDescription";
        //    GrdFailMode[1, 2] = "M/CDescription";
        //    GrdFailMode[0, 3] = "Requirement";
        //    GrdFailMode[1, 3] = "Requirement";
        //    GrdFailMode[0, 4] = "PotentialFailMode";
        //    GrdFailMode[1, 4] = "PotentialFailMode";
        //    GrdFailMode[0, 5] = "PotentialEffect";
        //    GrdFailMode[1, 5] = "PotentialEffect";
        //    GrdFailMode[0, 6] = "Sev";
        //    GrdFailMode[1, 6] = "Sev";
        //    GrdFailMode[0, 7] = "Class";
        //    GrdFailMode[1, 7] = "Class";
        //    GrdFailMode[0, 8] = "PotentialCause";
        //    GrdFailMode[1, 8] = "PotentialCause";
        //    GrdFailMode[0, 9] = "Occur";
        //    GrdFailMode[1, 9] = "Occur";
        //    GrdFailMode[0, 10] = "ControlPrevention";
        //    GrdFailMode[1, 10] = "ControlPrevention";
        //    GrdFailMode[0, 11] = "ControlDetection";
        //    GrdFailMode[1, 11] = "ControlDetection";
        //    GrdFailMode[0, 12] = "Detec";
        //    GrdFailMode[1, 12] = "Detec";
        //    GrdFailMode[0, 13] = "Rpn";
        //    GrdFailMode[1, 13] = "Rpn";
        //    GrdFailMode[0, 14] = "RecommendedAction";
        //    GrdFailMode[1, 14] = "RecommendedAction";
        //    GrdFailMode[0, 15] = "TargetCompDate";
        //    GrdFailMode[1, 15] = "TargetCompDate";

        //    GrdFailMode[0, 16] = "ActionResults";
        //    GrdFailMode[0, 17] = "ActionResults";
        //    GrdFailMode[0, 18] = "ActionResults";
        //    GrdFailMode[0, 19] = "ActionResults";
        //    GrdFailMode[0, 20] = "ActionResults";
        

        //    GrdFailMode[1, 16] = "Action Taken";

        //    GrdFailMode[1, 17] = "S";

        //    GrdFailMode[1, 18] = "O";

        //    GrdFailMode[1, 19] = "D";

        //    GrdFailMode[1, 20] = "RPN";

           


        //}

        private void GrdFill()
        {
            //GrdFailMode.Clear();
            GrdFailMode.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            GrdFailMode.Rows[0].AllowMerging = true;
            GrdFailMode.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Rows[1].AllowMerging = true;
            GrdFailMode.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdFailMode.Rows[2].AllowMerging = true;
            //GrdFailMode.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            GrdFailMode.Cols[0].AllowMerging = true;
            GrdFailMode.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[1].AllowMerging = true;
            GrdFailMode.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[2].AllowMerging = true;
            GrdFailMode.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            GrdFailMode.Cols[3].AllowMerging = true;

            GrdFailMode.Cols[3].AllowMerging = true;
            GrdFailMode.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[4].AllowMerging = true;

            GrdFailMode.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[5].AllowMerging = true;
            GrdFailMode.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[6].AllowMerging = true;
            GrdFailMode.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[7].AllowMerging = true;
            GrdFailMode.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[8].AllowMerging = true;
            GrdFailMode.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[9].AllowMerging = true;
            GrdFailMode.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[10].AllowMerging = true;
            GrdFailMode.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[11].AllowMerging = true;
            GrdFailMode.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[12].AllowMerging = true;
            GrdFailMode.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[13].AllowMerging = true;
            GrdFailMode.Cols[13].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[14].AllowMerging = true;
            GrdFailMode.Cols[14].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[15].AllowMerging = true;
            GrdFailMode.Cols[15].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[16].AllowMerging = true;
            GrdFailMode.Cols[16].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            GrdFailMode.Cols[17].AllowMerging = true;
            GrdFailMode.Cols[17].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdFailMode.Cols[16].AllowMerging = true;
            //GrdFailMode.Cols[16].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdFailMode.Cols[17].AllowMerging = true;
            //GrdFailMode.Cols[17].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdFailMode.Cols[18].AllowMerging = true;
            //GrdFailMode.Cols[18].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdFailMode.Cols[19].AllowMerging = true;
            //GrdFailMode.Cols[19].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            GrdFailMode[0, 0] = "SI.No";
            GrdFailMode[1, 0] = "SI.No";

            GrdFailMode[0, 1] = "Process No";
            GrdFailMode[1, 1] = "Process No";

            GrdFailMode[0, 2] = "Process Step";
            GrdFailMode[1, 2] = "Process Step";

            GrdFailMode[0, 3] = "M/C Description";
            GrdFailMode[1, 3] = "M/C Description";

            GrdFailMode[0, 4] = "Requirement";
            GrdFailMode[1, 4] = "Requirement";

            GrdFailMode[0, 5] = "Potential Fail Mode";
            GrdFailMode[1, 5] = "Potential Fail Mode";

            GrdFailMode[0, 6] = "Potential Effect";
            GrdFailMode[1, 6] = "Potential Effect";

            GrdFailMode[0, 7] = "Sevority";
            GrdFailMode[1, 7] = "Sevority";

            GrdFailMode[0, 8] = "Class";
            GrdFailMode[1, 8] = "Class";

            GrdFailMode[0, 9] = "Potential Cause";
            GrdFailMode[1, 9] = "Potential Cause";

            GrdFailMode[0, 10] = "Occurrence";
            GrdFailMode[1, 10] = "Occurrence";

            GrdFailMode[0, 11] = "Control Prevention";
            GrdFailMode[1, 11] = "Control Prevention";

            GrdFailMode[0, 12] = "Control Detection";
            GrdFailMode[1, 12] = "Control Detection";

            GrdFailMode[0, 13] = "Detection";
            GrdFailMode[1, 13] = "Detection";

            GrdFailMode[0, 14] = "RPN";
            GrdFailMode[1, 14] = "RPN";

            GrdFailMode[0, 15] = "Recommended Action";
            GrdFailMode[1, 15] = "Recommended Action";

            GrdFailMode[0, 16] = "Target Completion Date";
            GrdFailMode[1, 16] = "Target Completion Date";

            GrdFailMode[0, 17] = "Responsibility";
            GrdFailMode[1, 17] = "Responsibility";

            // Group Header: ActionResults
            GrdFailMode[0, 18] = "Action Results";
            GrdFailMode[0, 19] = "Action Results";
            GrdFailMode[0, 20] = "Action Results";
            GrdFailMode[0, 21] = "Action Results";
            GrdFailMode[0, 22] = "Action Results";

            GrdFailMode[1, 18] = "Action Taken";
            GrdFailMode[1, 19] = "Sevority";
            GrdFailMode[1, 20] = "Occurrence";
            GrdFailMode[1, 21] = "Detection";
            GrdFailMode[1, 22] = "RPN";





        }

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdEditPotential.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectNPDProcessFMEA(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEditPotential.Rows.Add();
                            GrdEditPotential[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEditPotential[i + 1, 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEditPotential[i + 1, 3] = DS.Tables[0].Rows[i]["PartName"].ToString();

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
                        SW.SWComSearch("Select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a,Tbl_NpdPartMaster b,Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (select distinct d.PartNo from Tbl_NPDProcessFMEAHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Process1":
                        SW.SWComSearch("Select distinct a.Process from ViwNPDFMEA a where 1=1 ", "Process1", "a.Process", "", this, "where", "Process", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Entry":
                        SW.SWComSearch("select distinct Entryno,PartNo from Tbl_NPDProcessFMEAHd ", "Entry", "Entryno", "PartNo", this, "", "Entry No", "Part No", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerName from Tbl_CustomerHt", "Customer", "CustomerName", "", this, "", "Customer Name", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Process":
                        SW.SWComSearch("select distinct (a.ProcessNo + '.' + a.ProcessDescription) as ProcessNo from Tbl_NPDProcessFlowChartDt a,Tbl_NPDProcessFlowChartHd b where a.EntryNo=b.EntryNo and b.PartNo='" + TxtPartNo.Text + "'", "Process", "ProcessNo", "", this, "", "Process No", "Process Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Responsibility":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "Responsibility", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Customer":
                        TxtCustomerName.Text = FrmView.listvar;
                        break;

                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        //TxtCustomerCode.Text = FrmView.ListSubVar1;
                        TxtCustomerName.Text = FrmView.ListSubVar2;
                        break;
                 
                    case "ApprovedBy":
                        TxtApproved.Text = FrmView.ListSubVar;
                        break;

                    case "Process":
                        int selectedRow = GrdFailMode.Row;
                        GrdFailMode[selectedRow, 2] = FrmView.listvar;
                        break;

                    case "Process1":
                        int selectedRow1 = GrdFailMode.Row;
                        GrdFailMode.Cols[2].AllowEditing = false;
                        GrdFailMode[selectedRow1, 2] = FrmView.listvar;

                        break;
                    case "Responsibility":
                        int selectedRow2 = GrdFailMode.Row ;
                        GrdFailMode[selectedRow2, 17] = FrmView.ListSubVar;
                      
                        break;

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                FrmV.ShowDialog(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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

        private void TxtCustomerName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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
                    TxtPrepared.Text = MdlAuto.StrUserName;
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
                        TxtPrepared.Text = MdlAuto.StrUserName;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEditPotential);
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtKeyDate.Text = Convert.ToDateTime((DTP1.Text)).ToString("dd/MM/yyyy");
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            TxtRevDate.Text = Convert.ToDateTime((DTP2.Text)).ToString("dd/MM/yyyy");
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            TxtDateOrig.Text = Convert.ToDateTime((DTP3.Text)).ToString("dd/MM/yyyy");
        }

        private void GrdFailMode_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNoComp1(GrdFailMode);
        }

        private void GrdEditPotential_MouseClick(object sender, MouseEventArgs e)
        {

            try
            {
                if (GrdEditPotential.MouseRow > 0)
                {
                    int CurrentRow = GrdEditPotential.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEditPotential[CurrentRow, 1]) != "" || Convert.ToString(GrdEditPotential[CurrentRow, 1]) != null)
                        {
                            if (GrdEditPotential.ColSel == 5)
                            {
                                SW.SetFunctionalrights("NPD", "Potential Failure Mode and Effect Analysis");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdEditPotential[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEditPotential[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                GrdFill();
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp, "SelectHd");
                                DisplayDtTable(sp, "SelectDt");
                                DisplayDtTable1(sp, "SelectFMEA");
                                TbPotential.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdFailMode.Col = 1;
                                TxtPrepared.Text = MdlAuto.StrUserName;

                            }
                            else if (GrdEditPotential.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Potential Failure Mode and Effect Analysis");
                                StrAction = "Delete";
                                GrdEditPotential.Col = 1;
                                string SchNo = Convert.ToString(GrdEditPotential[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdEditPotential[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDProcessFMEA(Convert.ToString(GrdEditPotential[CurrentRow, 1]), "Delete");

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
                                            GrdFailMode.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            SW.SetFunctionalrights("NPD", "Potential Failure Mode and Effect Analysis");
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            GrdFailMode.Rows.Count = 2;
                                            int Row = GrdFailMode.Row;
                                            TxtPrepared.Text = MdlAuto.StrUserName;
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

            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        private void GrdFailMode_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (GrdFailMode.ColSel == 2)
                {
                    GrdFailMode.Cols[2].AllowEditing = false;
                    Callsearch("Process1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdFailMode.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdFailMode);
                    SW.SWRowHeaderNocomp1(GrdFailMode);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdFailMode);
                SW.SWRowHeaderNocomp1(GrdFailMode);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdFailMode, GrdFailMode.Cols.Count, 14);
                SW.SWRowHeaderNocomp1(GrdFailMode);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustomerName_KeyDown(object sender, KeyEventArgs e)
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                        FrmV.Show(this);
                    }
                }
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
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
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

        private void GrdFailMode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                if (GrdFailMode.ColSel == 2)
                {
                    GrdFailMode.Cols[1].AllowEditing = false;
                    Callsearch("Process1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                    FrmV.Show(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (GrdFailMode.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdFailMode);
                    SW.SWRowHeaderNocomp1(GrdFailMode);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdFailMode);
                SW.SWRowHeaderNocomp1(GrdFailMode);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdFailMode, GrdFailMode.Cols.Count, 14);
                SW.SWRowHeaderNocomp1(GrdFailMode);
            }
        }

        private void TxtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApproved_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void GrdFailMode_Click(object sender, EventArgs e)
        {
            int CurrentRow = GrdFailMode.RowSel;
            if ((GrdFailMode.ColSel == 6))

            {
                //GrdDetails();
                groupBox1.Visible = true;
                GrdFailMode.Visible = false;
                FGrdEFMEA.Visible = true;
                TxtInnPartNo.Text = TxtPartNo.Text;
                TxtInnPartName.Text = TxtPartName.Text;
                TxtProcess.Text = Convert.ToString(GrdFailMode[CurrentRow, 2]);
                TxtRequirement.Text = Convert.ToString(GrdFailMode[CurrentRow, 4]);
                FGrdEFMEA.Rows.Count = 1;
                //FGrdEFMEA.Rows.Count = 2;
                //GrdDetails();
              
                if (StrAction == "Save")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdFailMode[CurrentRow, 3])))
                    {
                     
                        //if (DtData1.Rows.Count >= 1)
                        if (ChkInnerData(DtData1, "DtData1", TxtInnPartNo.Text, TxtRequirement.Text, TxtProcess.Text) == true)
                        {
                            //{
                            FillInnerGrid(DtData1, "DtData1");
                        }
                        else
                        {
                            FGrdEFMEA.Rows.Count = 1;
                            GrdDetails();
                           
                        }
                    }
                  
                    
                }
           
                else if (StrAction == "Update")
                {
                    if (DtData1.Rows.Count >= 1)
                    {
                        //String EntryNo = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
                        //DtData1 = BL.SelectNPDPLCP(EntryNo, "SelectDt1", Convert.ToString(FGrdPLCP[CurrentRow, 1]));
                        FillInnerGrid(DtData1, "DtData1");
                    }
                }
                //GrdDetails();
            }

            if ((GrdFailMode.ColSel == 13 || GrdFailMode.ColSel == 14))
            {
                double Avg15, Avg16, Avg17, Avg18 = 0;
                Avg15 = Convert.ToDouble(GrdFailMode[CurrentRow, 7]);
                Avg16 = Convert.ToDouble(GrdFailMode[CurrentRow, 10]);
                Avg17 = Convert.ToDouble(GrdFailMode[CurrentRow, 13]);
                Avg18 = (Avg15 * Avg16 * Avg17);
               GrdFailMode[CurrentRow, 13] = Avg18.ToString("F2");
               
            
            }
             
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int CurrentRow = GrdFailMode.RowSel;
                if (Convert.ToString(GrdFailMode[CurrentRow, 2]) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {

                        FGrdEFMEA.Rows.Count = 1;
                        //FGrdEFMEA.Rows.Count = 2;
                      
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ProcessStep"].ToString() == Convert.ToString(GrdFailMode[CurrentRow, 2])) & (DtData1.Rows[inti]["Requirement"].ToString() == Convert.ToString(GrdFailMode[CurrentRow, 3])))
                            {
                                FGrdEFMEA.Rows.Add();                               
                                FGrdEFMEA[intr + 1, 1] = DataTab.Rows[inti]["PotentialEffects"].ToString();
                                FGrdEFMEA[intr + 1, 2] = DataTab.Rows[inti]["PotentialReason"].ToString();
                                FGrdEFMEA[intr + 1, 3] = DataTab.Rows[inti]["Severity"].ToString();
                                FGrdEFMEA[intr + 1, 4] = DataTab.Rows[inti]["Class"].ToString();
                                FGrdEFMEA[intr + 1, 5] = DataTab.Rows[inti]["Occurence"].ToString();
                                FGrdEFMEA[intr + 1, 6] = DataTab.Rows[inti]["ControlPrevention"].ToString();
                                FGrdEFMEA[intr + 1, 7] = DataTab.Rows[inti]["ControlDetection"].ToString();
                                FGrdEFMEA[intr + 1, 8] = DataTab.Rows[inti]["Detectability"].ToString();
                                TxtInnPartNo.Text = DataTab.Rows[inti]["InnPartNo"].ToString();
                                TxtInnPartName.Text = DataTab.Rows[inti]["InnPartName"].ToString();

                                intr += 1;
                            }
                            //else if((DtData1.Rows[inti]["ProcessStep"].ToString() != Convert.ToString(GrdFailMode[CurrentRow, 1])) & (DtData1.Rows[inti]["Requirement"].ToString() != Convert.ToString(GrdFailMode[CurrentRow, 2])))
                            //{
                            //    GrdDetails();
                            //}
                        }
                        //if (FGrdEFMEA.Rows.Count == 1)
                        //{
                        //    //FGrdEFMEA.Rows.Add();
                        //    GrdDetails();
                        //}
                       

                    }
                }
                //GrdDetails();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            InnerDataDel(DtData1);
            FGrdEFMEA.Rows.Count = 6;
            for (int i = 0; i < FGrdEFMEA.Rows.Count - 1; i++)
            {
                string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
                DRow1 = DtData1.NewRow();
                //DtData1.Rows.Clear();
                int CurrentRow = FGrdEFMEA.RowSel;
                DRow1["EntryNo"] = Convert.ToString(com);
                //DRow2["ProcessNo"] = Convert.ToString(FGrdPLCP[CurrentRow, 1]);
                //DRow2["ProcessName"] = Convert.ToString(FGrdPLCP[CurrentRow, 2]);
                DRow1["PotentialEffects"] = Convert.ToString(FGrdEFMEA[i + 1, 1]);
                DRow1["PotentialReason"] = Convert.ToString(FGrdEFMEA[i + 1, 2]);
                DRow1["Severity"] = Convert.ToString(FGrdEFMEA[i + 1, 3]);
                DRow1["Class"] = Convert.ToString(FGrdEFMEA[i + 1, 4]);
                DRow1["Occurence"] = Convert.ToString(FGrdEFMEA[i + 1, 5]);
                DRow1["ControlPrevention"] = Convert.ToString(FGrdEFMEA[i + 1, 6]);
                DRow1["ControlDetection"] = Convert.ToString(FGrdEFMEA[i + 1, 7]);
                DRow1["Detectability"] = Convert.ToString(FGrdEFMEA[i + 1, 8]);
                DRow1["InnPartNo"] = TxtInnPartNo.Text;
                DRow1["InnPartName"] = TxtInnPartName.Text;
                DRow1["ProcessStep"] = TxtProcess.Text;
                DRow1["Requirement"] = TxtRequirement.Text;
               
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
                
            }
            //CalculateTotal();
            FGrdEFMEA.Visible = false;
            groupBox1.Visible = true;
            GrdFailMode.Visible = true;
            
        }


        private bool ChkInnerData(DataTable DataTab, String st, String PartNo, String Req, String Processstep)
        {
            //try
            //{
            //    int CurrentRow = GrdFailMode.RowSel;
            //    string EntryNo = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text);

            //    int j = 0;
            //    j = DT1.Rows.Count;
            //    if ((j > 0))
            //    {
            //        while ((j > 0))
            //        {
            //            string InnPartNo = TxtPartNo.Text;
            //            string InnPartName = TxtPartName.Text;
            //            string Process = Convert.ToString(GrdFailMode[CurrentRow, 1]);
            //            string Requirement = Convert.ToString(GrdFailMode[CurrentRow, 2]);


            //            //if ((DtData2.Rows[j - 1]["PCPLNo"].ToString() == PCPLNo) && (DtData2.Rows[j - 1]["InnerProcessNo"].ToString() == InnerProcessNo) & (DtData2.Rows[j - 1]["InnerPartNo"].ToString() == InnerPartNo))
            //            if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == EntryNo & (DtData1.Rows[j - 1]["InnPartNo"].ToString() == TxtInnPartNo.Text) & (DtData1.Rows[j - 1]["ProcessStep"].ToString() == TxtProcess.Text) & (DtData1.Rows[j - 1]["Requirement"].ToString() == TxtRequirement.Text)))
            //            {
            //                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
            //            }
            //            j -= 1;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            bool ChkInnerData = false;

            //if (Convert.ToString(GrdDespatch.CurrentRow.Cells["Uom"].Value) != String.Empty)
            //{
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    FGrdEFMEA.Rows.Count = 1;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["InnPartNo"].ToString() == PartNo) & (DtData1.Rows[inti]["Requirement"].ToString() == Req) & (DtData1.Rows[inti]["ProcessStep"].ToString() == Processstep)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
           // }

            return ChkInnerData;


        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int CurrentRow = GrdFailMode.RowSel;
                string EntryNo = Convert.ToString(TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text);

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string InnPartNo = TxtPartNo.Text;
                        string InnPartName = TxtPartName.Text;
                        string Process = Convert.ToString(GrdFailMode[CurrentRow, 2]);
                        string Requirement = Convert.ToString(GrdFailMode[CurrentRow, 3]);
                     

                        //if ((DtData2.Rows[j - 1]["PCPLNo"].ToString() == PCPLNo) && (DtData2.Rows[j - 1]["InnerProcessNo"].ToString() == InnerProcessNo) & (DtData2.Rows[j - 1]["InnerPartNo"].ToString() == InnerPartNo))
                        if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == EntryNo & (DtData1.Rows[j - 1]["InnPartNo"].ToString() == TxtInnPartNo.Text) & (DtData1.Rows[j - 1]["ProcessStep"].ToString() == TxtProcess.Text) & (DtData1.Rows[j - 1]["Requirement"].ToString() == TxtRequirement.Text)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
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

            try
            {
                FGrdEFMEA.Rows.Count = 1;
                GrdFailMode.Visible = true;
               


                BtnSubmit.Visible = true;
                BtnCancel.Visible = true;

                FGrdEFMEA.Visible = false;


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDetails()
        {
            //FlexGrdRiskana.Rows.Count = 1;
            //for (int i = 0; i < FlexGrdRiskana.Rows.Count - 1 ; i++)
            //{
            FGrdEFMEA.Rows.Add(5);
            //FGrdEFMEA.Cols.Count = 6;
           // FGrdEFMEA.Rows.Count = 1;
            (FGrdEFMEA[1, 1]) = "NP";
            (FGrdEFMEA[2, 1]) = "ASSY";
            (FGrdEFMEA[3, 1]) = "CUSTOMER";
            (FGrdEFMEA[4, 1]) = "FIELD";
            (FGrdEFMEA[5, 1]) = "SAFETY";
          
            
        }

        private void GrdFailMode_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = GrdFailMode.Row;
            //int CurrentRow = FlexGrdAAPQP.Row;

            if (GrdFailMode.ColSel == 1 && Convert.ToString(GrdEditPotential.RowSel) !="2")
            {

                Callsearch("Process1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                FrmV.Show(this);
             }

            if (GrdFailMode.ColSel == 17)
            {

                Callsearch("Responsibility");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FMEA");
                FrmV.Show(this);
            }
        }

        private void CalculateTotal()
        {
            int currentRow = GrdFailMode.Row;
            double Avg, Avg1, Avg2, Avg3, Avg4 = 0;

            Avg = Convert.ToDouble(FGrdEFMEA[1, 3]);
            Avg1 = Convert.ToDouble(FGrdEFMEA[2, 3]);
            Avg2 = Convert.ToDouble(FGrdEFMEA[3, 3]);
            Avg3 = Convert.ToDouble(FGrdEFMEA[4, 3]);
            Avg4 = Convert.ToDouble(FGrdEFMEA[5, 3]);
            double a = Math.Max(Avg, Avg1);
            double b = Math.Max(a, Avg2);
            double c = Math.Max(b, Avg3);
            double d = Math.Max(b, Avg4);

            GrdFailMode[currentRow, 6] = d.ToString("F2");
            //for (int i = 1; i < GrdFailMode.Rows.Count - 1; i++)
            //{
            //    GrdFailMode[i + 1, 5] = d.ToString("F2");
            //}
                double Avg5, Avg6, Avg7, Avg8, Avg9 = 0;
                Avg5 = Convert.ToDouble(FGrdEFMEA[1, 5]);
                Avg6 = Convert.ToDouble(FGrdEFMEA[2, 5]);
                Avg7 = Convert.ToDouble(FGrdEFMEA[3, 5]);
                Avg8 = Convert.ToDouble(FGrdEFMEA[4, 5]);
                Avg9 = Convert.ToDouble(FGrdEFMEA[5, 5]);
                double a1 = Math.Max(Avg5, Avg6);
                double b1 = Math.Max(a1, Avg7);
                double c1 = Math.Max(b1, Avg8);
                double d1 = Math.Max(c1, Avg9);
                GrdFailMode[currentRow, 10] = d1.ToString("F2");
                //for (int i = 1; i < GrdFailMode.Rows.Count - 1; i++)
                //{
                //    GrdFailMode[i + 1, 8] = d1.ToString("F2");
                //}
                double Avg10, Avg11, Avg12, Avg13, Avg14 = 0;
                Avg10 = Convert.ToDouble(FGrdEFMEA[1, 8]);
                Avg11 = Convert.ToDouble(FGrdEFMEA[2, 8]);
                Avg12 = Convert.ToDouble(FGrdEFMEA[3, 8]);
                Avg13 = Convert.ToDouble(FGrdEFMEA[4, 8]);
                Avg14 = Convert.ToDouble(FGrdEFMEA[5, 8]);
                double a2 = Math.Max(Avg10, Avg11);
                double b2 = Math.Max(a2, Avg12);
                double c2 = Math.Max(b2, Avg13);
                double d2 = Math.Max(c2, Avg14);
                GrdFailMode[currentRow, 12] = d2.ToString("F2");
                //for (int i = 1; i < GrdFailMode.Rows.Count - 1; i++)
                //{
                //    GrdFailMode[i + 1, 11] = d2.ToString("F2");
                //}
               
            }
       
        private void GrdFailMode_LeaveCell(object sender, EventArgs e)
        {
            //GrdFailMode.Cols[1].AllowEditing = true;
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DtData.Rows.Clear();
            for (int i = 2; i < GrdFailMode.Rows.Count ; i++)
            {
                //DtData.Rows.Clear();
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Process"] = Convert.ToString(GrdFailMode[i , 2]);
                //DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                //DtData.Rows.Clear();
            }

           // DataTable dt = BL.selectNPDFMEA("FMEA", DtData);
        }

        private void GrdFailMode_Validated(object sender, EventArgs e)
        {
            
        }

        private void FGrdEFMEA_LeaveCell(object sender, EventArgs e)
        {
            //CalculateTotal();
        }

        private void FGrdEFMEA_Validated(object sender, EventArgs e)
        {
            CalculateTotal();
        }

        private void FGrdEFMEA_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void TxtKeyDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtKeyDate);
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

        private void DTP2_KeyPress(object sender, KeyPressEventArgs e)
        {


        }

        private void TxtRevDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtRevDate);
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

        private void TxtDateOrig_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDateOrig);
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

        private void GrdFailMode_Enter(object sender, EventArgs e)
        {
            //GrdFailMode.Cols[1].AllowEditing = true;
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DtData.Rows.Clear();
            for (int i = 2; i < GrdFailMode.Rows.Count; i++)
            {
                //DtData.Rows.Clear();
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Process"] = Convert.ToString(GrdFailMode[i, 2]);  
                //DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);  
                //DtData.Rows.Clear();
            }

           // DataTable dt = BL.selectNPDFMEA("FMEA", DtData);
        }

        private void GrdFailMode_EnterCell(object sender, EventArgs e)
        {
            //GrdFailMode.Cols[1].AllowEditing = true;
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DtData.Rows.Clear();
            for (int i = 2; i < GrdFailMode.Rows.Count ; i++)
            {
                //DtData.Rows.Clear();
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Process"] = Convert.ToString(GrdFailMode[i, 2]);
                //DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                //DtData.Rows.Clear();
            }

            //DataTable dt = BL.selectNPDFMEA("FMEA", DtData);
        }

        private void GrdFailMode_MouseClick(object sender, MouseEventArgs e)
        {
            //GrdFailMode.Cols[1].AllowEditing = true;
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DtData.Rows.Clear();
            for (int i = 2; i < GrdFailMode.Rows.Count ; i++)
            {
                //DtData.Rows.Clear();
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Process"] = Convert.ToString(GrdFailMode[i, 2]);
                //DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                //DtData.Rows.Clear();
            }

            //DataTable dt = BL.selectNPDFMEA("FMEA", DtData);
        }

        private void GrdFailMode_CellChanged(object sender, RowColEventArgs e)
        {

            try
            {
                // Only for first column (Process No)
                if (e.Col == 1 && e.Row >= GrdFailMode.Rows.Fixed)
                {
                    string selectedValue = Convert.ToString(GrdFailMode[e.Row, e.Col]);

                    // If user cleared the combo cell, clear Process Step column
                    if (string.IsNullOrEmpty(selectedValue))
                    {
                        GrdFailMode[e.Row, 2] = string.Empty;
                        return;
                    }

                    // Find first row with the same Process No
                    int firstRow = -1;
                    for (int r = GrdFailMode.Rows.Fixed; r < GrdFailMode.Rows.Count; r++)
                    {
                        if (Convert.ToString(GrdFailMode[r, 1]) == selectedValue)
                        {
                            firstRow = r;
                            break;
                        }
                    }

                    // If a matching Process No exists, copy its Process Step (2nd column)
                    if (firstRow != -1 && firstRow != e.Row)
                    {
                        GrdFailMode[e.Row, 2] = GrdFailMode[firstRow, 2];
                    }
                    else
                    {
                        // No existing Process No — clear Process Step (so user can enter new)
                        GrdFailMode[e.Row, 2] = string.Empty;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }
        }

        private void GrdFailMode_AfterEdit(object sender, RowColEventArgs e)
        {
            try
            {
                // Run validation only for the 5th column (index 4)
                if (e.Col == 5)
                {
                    string currentValue = Convert.ToString(GrdFailMode[e.Row, 5]);

                    if (string.IsNullOrEmpty(currentValue))
                        return;

                    // Check if the same value already exists in another row
                    for (int r = GrdFailMode.Rows.Fixed; r < GrdFailMode.Rows.Count; r++)
                    {
                        if (r != e.Row)
                        {
                            string existingValue = Convert.ToString(GrdFailMode[r, 5]);
                            if (string.Compare(existingValue, currentValue, true) == 0) // Case-insensitive check
                            {
                                MessageBox.Show("This Potential Fail Mode already exists.",
                                                "Duplicate Entry", MessageBoxButtons.OK, MessageBoxIcon.Warning);

                                // Clear the duplicate entry and refocus
                                GrdFailMode[e.Row, 5] = "";
                                GrdFailMode.Row = e.Row;
                                GrdFailMode.Col = 5;
                                GrdFailMode.StartEditing();
                                return;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
            }

        }
    }
}