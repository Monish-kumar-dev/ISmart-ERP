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
    public partial class FrmNPDProcessInput : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        DataTable DtData = new DataTable();
        int _intIncNo;
        DataTable dt = new DataTable();

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        public FrmNPDProcessInput()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedBy.Text = MdlAuto.StrUserName;
        }

        private void FrmProcessInput_Load(object sender, EventArgs e)
        {
            try
            {
                //GrdFill();
                GrdProcessPart.Rows.Count = 1;
                GrdProcessPart.Rows.Count = 2;
                SW.SWRowHeaderNocomp(GrdProcessPart);
                SW.SWRowHeaderNoComp(GrdProcessInput);
                //SW.SWGridColor(GrdProcessAssumptions);
                SW.SWRowHeaderNoComp(GrdProcessAssumptions);
                //SW.SWGridColor(GrdQualityCriteria);
                SW.SWRowHeaderNoComp(GrdQualityCriteria);
              
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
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

        private void FrmProcessInput_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("NPD", "Process Input");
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

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {

        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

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
                    GrdProcessInput.Rows.Count = 1;
                    GrdProcessAssumptions.Rows.Count = 1;
                    GrdQualityCriteria.Rows.Count = 1;
                    GrdProcessPart.Rows.Count = 1;
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    //AutoGen();
                    TxtLocationCode.Focus();
                    FillGrid();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {

        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {

        }

        private void TxtVendorcode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtVendorcode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtVendorcode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtVendorcode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtVendorcode_Leave(object sender, EventArgs e)
        {

        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDProcessInputHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
            DataTable DtData1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;
            DataRow DRow1 = null;
            DataRow DRow2 = null;
            DataRow DRow3 = null;
            //DRow["EntryNo"] = Convert.ToString(TxtEntryNo.Text);
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("FailureDetails", typeof(string)));
            DtData.Columns.Add(new DataColumn("PossibleReason", typeof(string)));
            DtData.Columns.Add(new DataColumn("CounterMeasure", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < GrdProcessInput.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["FailureDetails"] = Convert.ToString(GrdProcessInput[i + 1 , 1]);
                DRow["PossibleReason"] = Convert.ToString(GrdProcessInput[i + 1, 2]);
                DRow["CounterMeasure"] = Convert.ToString(GrdProcessInput[i + 1, 3]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

          
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Description", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Productivity", typeof(String)));
            DtData1.Columns.Add(new DataColumn("CycleTime", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ProcessCapability", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ManufacturingCost", typeof(String)));
            DtData1.Columns.Add(new DataColumn("Basis", typeof(String)));



            for (int i = 0; i < GrdProcessPart.Rows.Count - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = Convert.ToString(com);
                DRow1["Description"] = Convert.ToString(GrdProcessPart[i + 1, 1]);
                DRow1["Productivity"] = Convert.ToString(GrdProcessPart[i + 1, 2]);
                DRow1["CycleTime"] = Convert.ToString(GrdProcessPart[i + 1, 3]);
                DRow1["ProcessCapability"] = Convert.ToString(GrdProcessPart[i + 1, 4]);
                DRow1["ManufacturingCost"] = Convert.ToString(GrdProcessPart[i + 1, 5]);
                DRow1["Basis"] = Convert.ToString(GrdProcessPart[i + 1, 6]);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
               }
            
            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData2.Columns.Add(new DataColumn("PrimaryPacking", typeof(String)));
            DtData2.Columns.Add(new DataColumn("PrimaryPackingSize", typeof(String)));
            DtData2.Columns.Add(new DataColumn("Quality", typeof(String)));
            DtData2.Columns.Add(new DataColumn("SecondaryPacking", typeof(String)));
            DtData2.Columns.Add(new DataColumn("SecondaryPackingSize", typeof(String)));
            DtData2.Columns.Add(new DataColumn("Quality1", typeof(String)));
            DtData2.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));

            
            for (int i = 0; i < GrdProcessAssumptions.Rows.Count - 1; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["EntryNo"] = Convert.ToString(com);
                DRow2["PrimaryPacking"] = Convert.ToString(GrdProcessAssumptions[i + 1 , 1]);
                DRow2["PrimaryPackingSize"] = Convert.ToString(GrdProcessAssumptions[i + 1, 2]);
                DRow2["Quality"] = Convert.ToString(GrdProcessAssumptions[i + 1, 3]);
                DRow2["SecondaryPacking"] = Convert.ToString(GrdProcessAssumptions[i + 1, 4]);
                DRow2["SecondaryPackingSize"] = Convert.ToString(GrdProcessAssumptions[i + 1, 5]);
                DRow2["Quality1"] = Convert.ToString(GrdProcessAssumptions[i + 1, 6]);
                DRow2["Remarks"] = Convert.ToString(GrdProcessAssumptions[i + 1, 7]);
                DRow2["SINo"] = Convert.ToInt32(i + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }

            DtData3.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData3.Columns.Add(new DataColumn("Criteria", typeof(String)));
            DtData3.Columns.Add(new DataColumn("Target", typeof(String)));
            DtData3.Columns.Add(new DataColumn("Basis", typeof(String)));
            DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));


            for (int i = 0; i < GrdQualityCriteria.Rows.Count - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["EntryNo"] = Convert.ToString(com);
                DRow3["Criteria"] = Convert.ToString(GrdQualityCriteria[i + 1, 1]);
                DRow3["Target"] = Convert.ToString(GrdQualityCriteria[i + 1, 2]);
                DRow3["Basis"] = Convert.ToString(GrdQualityCriteria[i + 1, 3]);
                DRow3["SINo"] = Convert.ToInt32(i + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }



            DtInsert = BL.NPDProcessInput(com.ToString(), TxtAccYear.Text, TxtEntryDt.Text, TxtCustCode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text, TxtLocationCode.Text, TxtLocationName.Text, CmbMoldToolDraw.Text,
                       CmbMoldToolDevelop.Text, CmbAnySimilarPart.Text, TxtSpecify1.Text, TxtSpecify2.Text, TxtSpecify3.Text, TxtCustWarrenty.Text, TxtWarrantyCost.Text, TxtCustComplaints1.Text,
                      TxtInternalRejection.Text, TxtProcessCapability.Text,TxtPerformance.Text,TxtProducts.Text,TxtCustassum.Text,TxtMachine.Text,TxtNewFac.Text,
                      TxtFailure.Text, TxtGuage.Text, TxtMacCapacity.Text, TxtCustReq.Text, TxtDrawing.Text, TxtStatuatory.Text, TxtRequirement.Text,
                      TxtSea.Text, TxtAdditional.Text, FlagType, DtAllocate, DtAllocate1, DtAllocate2, DtAllocate3, TmpInc, SWOT_MFG.MdlAuto.StrUserName,TxtPreparedBy.Text,TxtApprovedBy.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdProcessInput.Rows.Count = 1;
                GrdProcessInput.Rows.Count = 2;
                GrdProcessPart.Rows.Count = 1;
                GrdProcessPart.Rows.Count = 2;
             
                GrdProcessAssumptions.Rows.Count = 1;
                GrdProcessAssumptions.Rows.Count = 2;
                GrdQualityCriteria.Rows.Count = 1;
                GrdQualityCriteria.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                //GrdFill();
                //GrdProcessPart.Clear();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            GrdSProcessInput.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessInput("", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSProcessInput.Rows.Add();
                    //GrdSProcessInput.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSProcessInput[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSProcessInput[i + 1 , 2] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSProcessInput[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                  


                }
            }
            SW.SWRowHeaderNoComp(GrdSProcessInput);
        }
        private void BtnSubmit_Click_1(object sender, EventArgs e)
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
                if (TxtCustCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (CmbAnySimilarPart.Text == "Yes")
                {
                    if (TxtSpecify3.Text == "")
                    {
                        MessageBox.Show("Specify Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtLocationCode.Focus();
                        return;
                    }
                }
                //else
                //{
                //    if (SW.ValidateForm(this))
                //    {
                        if (SW.SWFlxGridValidate(GrdProcessInput))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
            //    }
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
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSProcessInput);
        }

        private void GrdSProcessInput_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSProcessInput.CurrentCell.ColumnIndex == 3)
            //        {
            //            FrmProcessInput_Activated("", e);
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            string sp = (Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
            //            string[] sps;
            //            sps = sp.Split("/".ToCharArray());
            //            TxtEntryNo.Text = sps[0].Substring(sps[0].Length - 5, 5);
            //            //TxtAccYear.Text = sps[1];
            //            DisplayHeaderTable(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
            //            DisplayDtTable(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
            //            DisplayDtTable1(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
            //            DisplayDtTable2(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
            //            DisplayDtTable3(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value));
                     
            //            TblCtrlAPQPProcessInput.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSProcessInput.CurrentCell.ColumnIndex == 4)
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
            //                DeleteDtData = BL.DeleteNPDProcessInput(Convert.ToString(GrdSProcessInput.CurrentRow.Cells[0].Value), "Delete");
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
        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessInput(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                if (Convert.ToString(DS.Tables[0].Rows[0]["EntryDt"]) == "")
                {
                    TxtEntryDt.Text = "";
                }
                else
                {
                    TxtEntryDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDt"]).ToString("dd/MM/yyyy");
                }
              //  TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString(); 
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                CmbMoldToolDraw.Text = DS.Tables[0].Rows[0]["MoldDesignedBy"].ToString();
                CmbMoldToolDevelop.Text = DS.Tables[0].Rows[0]["MoldDevelopedBy"].ToString();
                CmbAnySimilarPart.Text = DS.Tables[0].Rows[0]["AnySimilarParts"].ToString();
                TxtSpecify1.Text=DS.Tables[0].Rows[0]["Specify1"].ToString();
                TxtSpecify2.Text=DS.Tables[0].Rows[0]["Specify2"].ToString();
                TxtSpecify3.Text=DS.Tables[0].Rows[0]["Specify3"].ToString();
                TxtCustWarrenty.Text = DS.Tables[0].Rows[0]["CustomerWarrantyFailure"].ToString();
                TxtWarrantyCost.Text = DS.Tables[0].Rows[0]["WarrantyCost"].ToString();
                TxtCustComplaints1.Text = DS.Tables[0].Rows[0]["CustomerComplaints"].ToString();
                TxtInternalRejection.Text = DS.Tables[0].Rows[0]["InternalRejDetails"].ToString();
                TxtProcessCapability.Text = DS.Tables[0].Rows[0]["ProcessCapability"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtPerformance.Text = DS.Tables[0].Rows[0]["FunctionalandPerformanceReq"].ToString();
                TxtProducts.Text = DS.Tables[0].Rows[0]["AppConditions"].ToString();
                TxtCustassum.Text = DS.Tables[0].Rows[0]["CustomerAssumptions"].ToString();
                TxtMachine.Text = DS.Tables[0].Rows[0]["MachineandEquip"].ToString();
                TxtNewFac.Text = DS.Tables[0].Rows[0]["NewFacilitiesReq"].ToString();
                TxtFailure.Text = DS.Tables[0].Rows[0]["FailureModes"].ToString();
                TxtGuage.Text = DS.Tables[0].Rows[0]["GuagesandTestEquip"].ToString();
                TxtMacCapacity.Text = DS.Tables[0].Rows[0]["MachineCapacity"].ToString();
                TxtCustReq.Text = DS.Tables[0].Rows[0]["CustomerReq"].ToString();
                TxtDrawing.Text = DS.Tables[0].Rows[0]["Drawingandspec"].ToString();
                TxtStatuatory.Text = DS.Tables[0].Rows[0]["StatutoryandReg"].ToString();
                TxtRequirement.Text = DS.Tables[0].Rows[0]["SpecifiedorIntended"].ToString();
                TxtSea.Text = DS.Tables[0].Rows[0]["AddRequirement"].ToString();
                TxtAdditional.Text = DS.Tables[0].Rows[0]["IdentificationandTrace"].ToString(); 
            
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            GrdProcessInput.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessInput(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdProcessInput.Rows.Add();
                    GrdProcessInput[i + 1 ,1] = DS.Tables[0].Rows[i]["FailureDetails"].ToString();
                    GrdProcessInput[i + 1, 2] = DS.Tables[0].Rows[i]["PossibleReason"].ToString();
                    GrdProcessInput[i + 1, 3] = DS.Tables[0].Rows[i]["CounterMeasure"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(GrdProcessInput);
        }

        public void DisplayDtTable1(String EntryNo)
        {
            GrdProcessPart.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessInput(EntryNo, "SelectProcess");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdProcessPart.Rows.Add();
                    GrdProcessPart[i + 1, 1] = DS.Tables[0].Rows[i]["Description"].ToString();
                    GrdProcessPart[i + 1, 2] = DS.Tables[0].Rows[i]["Productivity"].ToString();
                    GrdProcessPart[i + 1, 3] = DS.Tables[0].Rows[i]["CycleTime"].ToString();
                    GrdProcessPart[i + 1, 4] = DS.Tables[0].Rows[i]["ProcessCapability"].ToString();
                    GrdProcessPart[i + 1, 5] = DS.Tables[0].Rows[i]["ManufacturingCost"].ToString();
                    GrdProcessPart[i + 1, 6] = DS.Tables[0].Rows[i]["Basis"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdProcessPart);
        }


        public void DisplayDtTable2(String EntryNo)
        {
            GrdProcessAssumptions.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessInput(EntryNo, "SelectInput");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdProcessAssumptions.Rows.Add();
                    GrdProcessAssumptions[i + 1 , 1] = DS.Tables[0].Rows[i]["PrimaryPacking"].ToString();
                    GrdProcessAssumptions[i + 1, 2] = DS.Tables[0].Rows[i]["PrimaryPackingSize"].ToString();
                    GrdProcessAssumptions[i + 1, 3] = DS.Tables[0].Rows[i]["Quality"].ToString();
                    GrdProcessAssumptions[i + 1, 4] = DS.Tables[0].Rows[i]["SecondaryPacking"].ToString();
                    GrdProcessAssumptions[i + 1, 5] = DS.Tables[0].Rows[i]["SecondaryPackingSize"].ToString();
                    GrdProcessAssumptions[i + 1, 6] = DS.Tables[0].Rows[i]["Quality1"].ToString();
                    GrdProcessAssumptions[i + 1, 7] = DS.Tables[0].Rows[i]["Remarks"].ToString();
                   
                }
            }
            SW.SWRowHeaderNocomp(GrdProcessAssumptions);
        }

        public void DisplayDtTable3(String EntryNo)
        {
            GrdQualityCriteria.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDProcessInput(EntryNo, "SelectAnalysis");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdQualityCriteria.Rows.Add();
                    GrdQualityCriteria[i + 1, 1] = DS.Tables[0].Rows[i]["Criteria"].ToString();
                    GrdQualityCriteria[i + 1, 2] = DS.Tables[0].Rows[i]["Target"].ToString();
                    GrdQualityCriteria[i + 1, 3] = DS.Tables[0].Rows[i]["Basis"].ToString();

                }
            }
            SW.SWRowHeaderNocomp(GrdQualityCriteria);
        }

        private void FrmProcessInput_Activated(object sender, EventArgs e)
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSEntryNo.Text != "")
                {
                    GrdSProcessInput.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    DS = BL.SelectNPDProcessInput(TxtSEntryNo.Text, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSProcessInput.Rows.Add();
                            GrdSProcessInput[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSProcessInput[i + 1, 2]  = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSProcessInput[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSProcessInput);
        }

        private void CmbMoldToolDraw_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbMoldToolDevelop_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbAnySimilarPart_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {  
          try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Entry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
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
                    case "Part":
                        SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_NPDProcessInputHd d where b.ItemCode=d.PartNo)", "Part", "b.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                      
                   case "Entry":
                        SW.SWComSearch("select distinct Entryno,PartNo,CustomerName from Tbl_NPDProcessInputHd ", "Entry", "Entryno", "PartNo", this, "", "Entry No", "Part No", "Asc", "CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                   case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                   //case "Customer":
                   //     SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //break; 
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

                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;

                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustCode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;

               GrdProcessPart.Rows.Count = 1;
               String PartNo = TxtPartNo.Text;
                DataSet DS = new DataSet();
                DS = BL.SelectNPDProcessInput(PartNo, "NPDPartMaster");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdProcessPart.Rows.Add();
                        GrdProcessPart[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessesIdentified"].ToString();
                     }
                }
                SW.SWRowHeaderNocomp(GrdProcessPart);
                        break;
                    //case "Customer":
                    //    TxtCustCode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                    FrmV.ShowDialog(this);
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

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_DoubleClick_1(object sender, EventArgs e)
        {
     
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.Show(this);
                    }
               // }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter_1(object sender, EventArgs e)
        {
            label25.Visible = true;
        }

        private void TxtPartNo_KeyDown_1(object sender, KeyEventArgs e)
        {
            
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Part");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
             //   }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            

        }

        private void TxtPartNo_KeyPress_1(object sender, KeyPressEventArgs e)
        {
           
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Leave_1(object sender, EventArgs e)
        {
            label25.Visible = false;
        }

        private void TxtCustName_DoubleClick(object sender, EventArgs e)
        {
            
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.Show(this);
                    }
              //  }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Enter(object sender, EventArgs e)
        {
            label26.Visible = true;
        }

        private void TxtCustName_KeyDown(object sender, KeyEventArgs e)
        {
         
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
            //    }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_KeyPress(object sender, KeyPressEventArgs e)
        {
            
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustName_Leave(object sender, EventArgs e)
        {
            label26.Visible = false;
        }
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                lblhelp2.Visible = true;
            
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
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.ShowDialog(this);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.ShowDialog(this);
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click_1(object sender, EventArgs e)
        {
             try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {                  
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GrdProcessInput.Rows.Count = 1;
                    GrdProcessInput.Rows.Count = 2;
                    GrdProcessAssumptions.Rows.Count = 1;
                    GrdProcessAssumptions.Rows.Count = 2;
                    GrdProcessPart.Rows.Count = 1;
                    GrdProcessPart.Rows.Count = 2;
                    GrdQualityCriteria.Rows.Count = 1;
                    GrdQualityCriteria.Rows.Count = 2;
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //GrdFill();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
             SW.SWRowHeaderNocomp(GrdProcessPart);
             SW.SWRowHeaderNoComp(GrdProcessInput);
             
             SW.SWRowHeaderNoComp(GrdProcessAssumptions);
             
             SW.SWRowHeaderNoComp(GrdQualityCriteria);
        }

        private void FrmProcessInput_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSProcessInput_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSProcessInput);
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblhelp2.Visible = false;
        }

        private void GrdProcessInput_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdProcessInput);
        }

        private void GrdSProcessInput_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSProcessInput);
        }

        private void GrdProcessInput_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSProcessInput);
        }

        private void TxtPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox9_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox8_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
            //    FrmV.ShowDialog(this);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartNo_DoubleClick_2(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProcessPart_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdProcessPart.Row;
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessPart, GrdProcessPart.Cols.Count, 13);
            }
              else
                {
                    e.SuppressKeyPress = false;
                }
           
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(GrdProcessPart);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdProcessPart);

            }
            SW.SWRowHeaderNocomp(GrdProcessPart);
        }


        private void GrdFill()
        {
            ////GrdProcessPart.Clear();
            //GrdProcessPart.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            //GrdProcessPart.Rows[1].AllowMerging = true;
            //GrdProcessPart.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            ////GrdProcessPart.Rows[2].AllowMerging = true;
            ////GrdProcessPart.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //GrdProcessPart.Cols[0].AllowMerging = true;
            //GrdProcessPart.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[1].AllowMerging = true;
            //GrdProcessPart.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[2].AllowMerging = true;
            //GrdProcessPart.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Rows[0].AllowMerging = true;
            //GrdProcessPart.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[3].AllowMerging = true;

            //GrdProcessPart.Cols[3].AllowMerging = true;
            //GrdProcessPart.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[4].AllowMerging = true;
            //GrdProcessPart.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[5].AllowMerging = true;
            //GrdProcessPart.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[6].AllowMerging = true;
            //GrdProcessPart.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[7].AllowMerging = true;
            //GrdProcessPart.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProcessPart.Cols[8].AllowMerging = true;
            //GrdProcessPart.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            //GrdProcessPart[0, 0] = "SI.No";
            //GrdProcessPart[1, 0] = "SI.No";
            //GrdProcessPart[0, 1] = "Description";
            //GrdProcessPart[1, 1] = "Description";
           



            //GrdProcessPart[0, 2] = "Target";
            //GrdProcessPart[0, 3] = "Target";
            //GrdProcessPart[0, 4] = "Target";
            //GrdProcessPart[0, 5] = "Target";
            //GrdProcessPart[0, 6] = "Target";
            //GrdProcessPart[0, 7] = "Target";
           

            //GrdProcessPart[1, 2] = "SheetShearing";

            //GrdProcessPart[1, 3] = "Blanking";

            //GrdProcessPart[1, 4] = "Numbering";

            //GrdProcessPart[1, 5] = "Forming1";

            //GrdProcessPart[1, 6] = "Forming2";

            //GrdProcessPart[1, 7] = "HolesPiercing";

            //GrdProcessPart[0, 8] = "Basis";
            //GrdProcessPart[1, 8] = "Basis";


        }

        private void GrdSProcessInput_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSProcessInput.MouseRow > 0)
                {
                    int CurrentRow = GrdSProcessInput.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSProcessInput[CurrentRow, 1]) != "" || Convert.ToString(GrdSProcessInput[CurrentRow, 1]) != null)
                        {
                            if (GrdSProcessInput.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Process Input");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSProcessInput[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSProcessInput[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                DisplayDtTable3(sp);
                                TblCtrlAPQPProcessInput.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdProcessInput.Col = 1;
                                TxtPreparedBy.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdSProcessInput.ColSel == 7)
                            {
                                SW.SetFunctionalrights("NPD", "Process Input");
                                StrAction = "Delete";
                                GrdSProcessInput.Col = 1;
                                string SchNo = Convert.ToString(GrdSProcessInput[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                              
                                //   if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSProcessInput[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                   if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDProcessInput(Convert.ToString(GrdSProcessInput[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                        //if (StrDeleteErrorResult == "547")
                                        //{
                                        //    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                        //}
                                    if (StrDeleteErrorResult == "No Error")
                                        {
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            TxtEntryNo.Clear();
                                            FillGrid();
                                            GrdSProcessInput.Rows.Count = 1;
                                            SW.SWCntrlsClear(this);
                                            SW.SetFunctionalrights("NPD", "Process Input");
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                            GrdSProcessInput.Rows.Count = 2;
                                            int Row = GrdSProcessInput.Row;
                                            TxtPreparedBy.Text = MdlAuto.StrUserName;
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

        private void GrdProcessInput_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessInput.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessInput);
                    SW.SWRowHeaderNocomp(GrdProcessInput);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessInput);
                SW.SWRowHeaderNocomp(GrdProcessInput);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessInput, GrdProcessInput.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessInput);
            }
        }

        private void GrdProcessPart_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessPart.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessPart);
                    SW.SWRowHeaderNocomp(GrdProcessPart);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessPart);
                SW.SWRowHeaderNocomp(GrdProcessPart);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessPart, GrdProcessPart.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessPart);
            }
        }

        private void GrdProcessAssumptions_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessAssumptions.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessAssumptions);
                    SW.SWRowHeaderNocomp(GrdProcessAssumptions);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessAssumptions);
                SW.SWRowHeaderNocomp(GrdProcessAssumptions);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessAssumptions, GrdProcessAssumptions.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessAssumptions);
            }
        }

        private void GrdQualityCriteria_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdQualityCriteria.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdQualityCriteria);
                    SW.SWRowHeaderNocomp(GrdQualityCriteria);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdQualityCriteria);
                SW.SWRowHeaderNocomp(GrdQualityCriteria);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdQualityCriteria, GrdQualityCriteria.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdQualityCriteria);
            }
        }

        private void TxtCustWarrenty_TextChanged(object sender, EventArgs e)
        {

        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TblCtrlAPQPProcessInput_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlAPQPProcessInput.SelectedTab.Text == "Edit")
                {
                    GrdSProcessInput.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    //GrdFill();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdSProcessInput.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        //GrdFill();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdSProcessInput);

        }

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.ShowDialog(this);
                    }
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1 && e.KeyCode != Keys.Escape)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress_2(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown_2(object sender, KeyEventArgs e)
        {
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                //   }
                //else
                //{
                //    MessageBox.Show("Location Should not be Empty");
                //}
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //        {
            //            Callsearch("Customer");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
            //            FrmV.Show(this);
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = true;
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    //if (TxtLocationCode.Text != "")
            //    //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        int keyCode = (int)Keys.F1;
            //        if ((int)e.KeyCode == keyCode)
            //        {
            //            Callsearch("Customer");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
            //            FrmV.Show(this);
            //        }
            //    }
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //    //    }
            //    //else
            //    //{
            //    //    MessageBox.Show("Location Should not be Empty");
            //    //}
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void label17_Click(object sender, EventArgs e)
        {

        }

        private void GrdProcessPart_KeyDown_2(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcessPart.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcessPart);
                    SW.SWRowHeaderNocomp(GrdProcessPart);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcessPart);
                SW.SWRowHeaderNocomp(GrdProcessPart);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcessPart, GrdProcessPart.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcessPart);
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                    FrmV.Show(this);

                }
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDProcessInput");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "NPDProcessInput");
                    fv.Show(this);
                }
                e.Handled = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}

