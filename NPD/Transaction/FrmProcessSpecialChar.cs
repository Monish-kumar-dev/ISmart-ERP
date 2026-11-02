using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
namespace SWOT_MFG
{
    public partial class FrmProcessSpecialChar : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate1 = new DataTable();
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

        public FrmProcessSpecialChar()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPrepared.Text = MdlAuto.StrUserName;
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
                        if (SW.SWFlxGridValidate(GrdProcess))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                GrdProcess.Rows.Count = 1;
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
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {

                _intIncNo = SW.SWGetMaxCode("Tbl_SpecialCharHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());



                //IncNo = SW.SWGetMaxCode("[Tbl_TeamFeasbilityHd]", "IncNo", "AccYear", "LocationCode", MdlAuto.StrAccYear, TxtLocationCode.Text);
                //TxtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IncNo));
                //TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //txtAccYear.Text = MdlAuto.StrAccYear;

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

        private void InsertTable(string Type)
        {
            int Feasible = 0, Feasible1 = 0, NotFeasible = 0;

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;
           


            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ProcessSpecialCharacteristics", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("Specification", typeof(String)));
            DtData.Columns.Add(new DataColumn("Symbol", typeof(String)));


            for (int i = 0; i < GrdProcess.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["ProcessSpecialCharacteristics"] = Convert.ToString(GrdProcess[i + 1, 1]);
                DRow["Specification"] = Convert.ToString(GrdProcess[i + 1, 2]);
                DRow["Symbol"] = Convert.ToString(GrdProcess[i + 1, 3]);
                //DRow["Remarks"] = Convert.ToString(GrdTeamFeasb.Rows[i].Cells[2].Value);

                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

            }

            DtAllocate1 = DtData1;
            DtInsert = BL.InsertSpecialCharacteristics(TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text, txtAccYear.Text, TxtEntryDate.Text, TxtCustcode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text, TxtPrepared.Text,
                                                   DtAllocate, Type, TmpInc, TxtLocationCode.Text, DtAllocate1, SWOT_MFG.MdlAuto.StrUserName, TxtApprovedBy.Text, TxtCustomerCode.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtPartNo.Focus();
                    FillGrid();
                    CodeGen();
                    GrdProcess.Rows.Count = 1;
                    GrdProcess.Rows.Count = 2;
                    TxtPrepared.Text = MdlAuto.StrUserName;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            
        }

        private void FillGrid()
        {
            GrdEdit.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectSpecialCharacteristics("","", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEdit.Rows.Add();
                    GrdEdit[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdEdit[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdEdit[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdEdit[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdEdit[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdEdit);
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Part":
                        SW.SWComSearch("select distinct PartNo,PartName,CustomerCode,CustomerName from Tbl_NPDTeamFeasbilityHd where partNo not in (select distinct a.PartNo from Tbl_SpecialCharHd a where PartNo=a.PartNo)", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("select distinct EntryNo,EntryDate,CustomerName,PartNo,PartName from Tbl_SpecialCharHd", "EntryNo", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "CustomerName", "Customer Name", "PartNo", "Part No", "PartName", "Part Name", "", "", "", "", "", 0, "");
                        break;
                    case "Customer":
                        SW.SWComSearch("select CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Character":
                        SW.SWComSearch("select distinct Characters from Tbl_FlowProcessInner", "Character", "Characters", "", this, "", "Characterstics", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MethodCheck":
                        SW.SWComSearch("select distinct MethOfCheck from Tbl_FlowProcessInner", "MethodCheck", "MethOfCheck", "", this, "", "Method Of Check", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtCustcode.Text = FrmView.ListSubVar1;
                        TxtCustName.Text = FrmView.ListSubVar2;

                        GrdProcess.Rows.Count = 1;
                        String PartNo = TxtPartNo.Text;
                        DataSet DS = new DataSet();
                        DS = BL.SelectSpecialCharacteristics(PartNo, "", "Details");
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                GrdProcess.Rows.Add();
                                GrdProcess[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessesIdentified"].ToString();
                            }
                        }
                        SW.SWRowHeaderNocomp(GrdProcess);
                        GrdProcess.Rows.Count = 1;
                        GrdProcess.Rows.Count = 2;
                        break;
                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        break;

                    //case "Customer":
                    //    TxtCustcode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Character":
                        int RowCount = flowgridinner.RowCount;
                        if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.Rows.Add();
                            flowgridinner.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount - 1].Cells[2].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            flowgridinner.CurrentRow.Cells[1].Value = FrmView.listvar;
                            flowgridinner.CurrentRow.Cells[2].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.CurrentRow.Cells[2];
                        }
                        break;

                    case "MethodCheck":
                        RowCount = flowgridinner.RowCount;
                        if ((flowgridinner.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.Rows.Add();
                            flowgridinner.Rows[RowCount - 1].Cells[8].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount].Cells[0].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount].Cells[0];
                        }
                        else
                        {
                            RowCount = flowgridinner.RowCount;
                            flowgridinner.CurrentRow.Cells[8].Value = FrmView.listvar;
                            flowgridinner.Rows[RowCount - 1].Cells[0].Selected = true;
                            flowgridinner.CurrentCell = flowgridinner.Rows[RowCount - 1].Cells[0];
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectSpecialCharacteristics(EntryNo,"", "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                
               // TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtPrepared.Text = DS.Tables[0].Rows[0]["PreparedByCFT"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                TxtApprovedBy.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();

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
            SW.SWRowHeaderNoComp(GrdEdit);
        }


        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                GrdProcess.Rows.Count = 1;
                // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectSpecialCharacteristics(EntryNo,"", "SelectDt");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    
                    for (int i = 0; i < row; i++)
                    {
                        GrdProcess.Rows.Add();
                        GrdProcess[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessSpecialCharacteristics"].ToString();
                        GrdProcess[i + 1, 2] = DS.Tables[0].Rows[i]["Specification"].ToString();
                        GrdProcess[i + 1, 3] = DS.Tables[0].Rows[i]["Symbol"].ToString();

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdProcess);
        }

        public void DisplayDtTable1(string EntryNo)
        {
           
                try
                {
                    DtData1 = BL.SelectSpecialCharac(EntryNo, "", "selectionProcess");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
         
           
            
        }

        public void DisplayDtTable2(string EntryNo)
        {

            try
            {
                DtData1 = BL.SelectSpecialCharac(EntryNo, "", "SelectCharcteristics");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }



        }
        private void GrdSTeamFeasb_CellContentClick(object sender, DataGridViewCellEventArgs e)
        
        {
            //try
            //{
            //    if (Convert.ToString(GrdSProcessSpec.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSProcessSpec.CurrentCell.ColumnIndex == 5)
            //        {
            //           // FrmTeamFeasbility_Activated("", e);
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            String[] Sps = Convert.ToString(GrdSProcessSpec.CurrentRow.Cells[0].Value).Split('/');
            //          //  TxtEntryNo.Text = Sps[0];
            //         //   txtAccYear.Text = Sps[1];
            //        //    String[] Sps = Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value).Split('/');
            //            TxtEntryNo.Text = Sps[0].Substring(Sps[0].Length - 5, 5); ;
            //            DisplayHeaderTable(Convert.ToString(GrdSProcessSpec.CurrentRow.Cells[0].Value));
            //            DisplayDtTable(Convert.ToString(GrdSProcessSpec.CurrentRow.Cells[0].Value));
            //            TblCtrlTeamFeasb.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSProcessSpec.CurrentCell.ColumnIndex == 6)
            //        {
            //           // FrmTeamFeasbility_Activated("", e);
            //            //if (MdlAuto.StrDelete == "0")
            //            //{
            //            //    MessageBox.Show("Delete not allow", CompanyName);
            //            //    return;
            //            //}

            //            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
            //            {
            //                String StrDeleteErrorResult;
            //                DataTable DeleteDtData = new DataTable();
            //                DeleteDtData = BL.DeleteSpecialCharacteristics(Convert.ToString(GrdSProcessSpec.CurrentRow.Cells[0].Value), "Delete");
            //                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
            //                if (StrDeleteErrorResult == "547")
            //                {
            //                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
            //                }
            //                else if (StrDeleteErrorResult == "No Error")
            //                {
            //                    MessageBox.Show("Deleted Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                    TxtSEntryNo.Clear();
            //                    FillGrid();
            //                    CodeGen();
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


        private void FrmTeamFeasbility_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
             //   Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Team Feasibility Commitment", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
            //    Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Team Feasibility Commitment", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void GrdSTeamFeasb_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //SW.SWRowHeaderNoComp(GrdSThingsRight);
        }

        private void GrdSTeamFeasb_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            //SW.SWRowHeaderNoComp(GrdSThingsRight);
        }
        private void FrmTeamFeasbility_FormClosing(object sender, FormClosingEventArgs e)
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
                //BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("NPD", "Special Characteristics");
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
                    SW.SetFunctionalrights("NPD", "Special Characteristics");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    CodeGen();
                    GrdProcess.Rows.Count = 1;
                    GrdProcess.Rows.Count = 2;
                    SW.SWRowHeaderNocomp(GrdProcess);
                    TxtPrepared.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTeamFeasbility_Load(object sender, EventArgs e)
        {
            try
            {
                //SW.SWFlexGridColor(GrdSpecialChar);
                SW.SWRowHeaderNoComp(GrdProcess);

                //SW.SWGridColor(GrdSProcessSpec);
                SW.SWRowHeaderNoComp(GrdEdit);

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
                CodeGen();

                DtData1.Columns.Add(new DataColumn("PartNo", typeof(String)));
                DtData1.Columns.Add(new DataColumn("PartName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CustCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CustName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Type", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Characters", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Specification", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TMinSign", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TolMinimum", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TMaxSign", typeof(String)));
                DtData1.Columns.Add(new DataColumn("TolMaximum", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Seviority", typeof(String)));
                DtData1.Columns.Add(new DataColumn("MethOfInsp", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtLocationCode.Text != "")
            //    {
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            Callsearch("Customer");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
            //            FrmV.Show(this);
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //        TxtLocationCode.Focus();
            //        return;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
           // }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                            TxtLocationCode.Focus();
                            return;
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
                }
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
               if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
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

        private void TxtCustcode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }

                lblhelp.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    lblhelp.Visible = true;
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
              if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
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

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TxtPartNo.ReadOnly = true;
                }
                else
                {
                    TxtPartNo.ReadOnly = true;
                }

                lblCustCode.Visible = false;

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
                if (TxtLocationCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should be Empty");
                    TxtLocationCode.Focus();
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (StrAction == "Save")
                {
                    lblCustCode.Visible = true;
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

                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                FrmV.Show(this);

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

                Callsearch("EntryNo");
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                Callsearch("EntryNo");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);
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

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {

                lblSHelp1.Visible = true;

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

                lblSHelp1.Visible = false;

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

                    GrdEdit.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string Search = Convert.ToString(TxtSEntryNo.Text);
                    DS = BL.SelectSpecialCharacteristics(Search,"", "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdEdit.Rows.Add();
                            GrdEdit[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdEdit[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdEdit[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdEdit[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdEdit[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
                SW.SWRowHeaderNoComp(GrdEdit);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            //TxtPrepared.Text = Convert.ToDateTime((DTP2.Text)).ToString("dd/MM/yyyy");
        }

        private void FrmTeamFeasbility_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTeamFeasb_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{

            //    if (GrdSpecialChar.RowCount > 1)
            //    {
            //        LblDelRow.Visible = true;
            //    }
            //    else
            //    {
            //        LblDelRow.Visible = false;
            //    }
            //    LblInsRow.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdTeamFeasb_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                LblDelRow.Visible = false;

                LblInsRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTeamFeasb_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode == Keys.F2)
            //    {
            //        SW.STRowDelete(GrdSpecialChar);
            //    }
            //    if (e.KeyCode == Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdSpecialChar.Rows.Insert(GrdSpecialChar.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdSpecialChar);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdTeamFeasb_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //SW.SWRowHeaderNoComp(GrdTeamFeasb);
        }

        private void GrdTeamFeasb_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            //SW.SWRowHeaderNoComp(GrdTeamFeasb);
        }

        private void TblCtrlTeamFeasb_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (TblCtrlTeamFeasb.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("NPD", "Special Characteristics");
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    GrdProcess.Rows.Count = 1;
                    //GrdThings.Rows.Count = 1;
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                    }
                }



            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdEdit);
        }

        private void GrdTeamFeasb_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void TxtTargetDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtPrepared);
                        e.Handled = true;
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);
                }
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            label19.Visible = true;
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("Location");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SpecialCharacteristics");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);

                }
            }
            else
            {
                e.Handled = true;
            }
            e.Handled = true;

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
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

        private void TxtEntryDate_Leave(object sender, EventArgs e)
        {
            //if (TxtEntryDate.Text != "")
            //{
            //    SW.IsDate(TxtEntryDate.Text);
            //    TxtEntryDate.Clear();
            //    TxtEntryDate.Focus();
            //}
            //else
            //{
            //    MessageBox.Show("Type Invalid Date");
            //}
        }

        private void TxtTargetDate_Leave(object sender, EventArgs e)
        {
           // TxtTargetDate.Text = Convert.ToDateTime((DTP2.Text)).ToString("dd/MM/yyyy");
        }

        private void GrdSTeamFeasb_Sorted(object sender, EventArgs e)
        {
            //SW.SWRowHeaderNoComp(GrdSThingsRight);
        }

        private void TxtTargetDate_Validated(object sender, EventArgs e)
        {
            //if (TxtTargetDate.Text.Length == 10)
            //{
            //    if (Convert.ToDateTime(TxtTargetDate.Text) > SW.SWDateNow())
            //    {
            //        MessageBox.Show("Date should not be greater then current date", SW.strCompanyName);
            //        TxtTargetDate.Clear();
            //    }


            //}
        }

        

       
        private void GrdEdit_MouseClick(object sender, MouseEventArgs e)
        {
            
            try
            {
                if (GrdEdit.MouseRow > 0)
                {
                    int CurrentRow = GrdEdit.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdEdit[CurrentRow, 1]) != "" || Convert.ToString(GrdEdit[CurrentRow, 1]) != null)
                        {
                            if (GrdEdit.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Special Characteristics");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";

                                
                                string sp = Convert.ToString(GrdEdit[CurrentRow, 1]);
                                //DataSet DS = new DataSet();
                                //  DS = BL.SelectSpecialCharacteristics(sp,"", "select");
                                // int row = DS.Tables[0].Rows.Count;
                                //  if (row > 0)
                                //        {
                    
                                //      for (int i = 0; i < row; i++)
                                //          {     
                                //           flowgridinner.Rows.Add();
                                //           flowgridinner[i + 1, 1] = DS.Tables[0].Rows[i]["ProcessSpecialCharacteristics"].ToString();
                                //      }
                                //string sp1 = SW.SWGet_Name("CustCode", "Tbl_NPDSpecialCharInner", "EntryNo", Convert.ToString(GrdEdit[CurrentRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdEdit[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);
                                DisplayDtTable1(sp);
                                DisplayDtTable2(sp);
                                TblCtrlTeamFeasb.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                GrdEdit.Col = 1;
                                TxtPrepared.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdEdit.ColSel == 7)
                            {
                                SW.SetFunctionalrights("NPD", "Special Characteristics");
                                StrAction = "Delete";
                                //GrdSProcessSpec.Col = 1;
                                //string SchNo = Convert.ToString(GrdEdit[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdEdit[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteSpecialCharacteristics(Convert.ToString(GrdEdit[CurrentRow, 1]),"", "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);


                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdEdit.Rows.Count = 1;
                                        GrdEdit.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPrepared.Text = MdlAuto.StrUserName;
                                            //int Row = GrdProcess.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                       
                                    }

                                    //}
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

        private void GrdEdit_KeyDown(object sender, KeyEventArgs e)
        {
            
          
        }

        private void GrdProcess_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdProcess.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdProcess);
                    SW.SWRowHeaderNocomp(GrdProcess);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdProcess);
                SW.SWRowHeaderNocomp(GrdProcess);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdProcess, GrdProcess.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdProcess);
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    TblCtrlTeamFeasb.Visible = false;
                    InnerPanel.Visible = true;
                    lblPartNo.Visible = true;
                    lblCustCode.Visible = true;
                    lblpartname.Visible = true;
                   
                    TxtInnPartNo.Visible = true;
                    TxtCustomerCode.Visible = true;
                    TxtInnPartName.Visible = true;
                    
                    flowgridinner.Visible = true;
                    btnook.Visible = true;
                    BtnCancel1.Visible = true;
                    //DataTable dt = BL.SelectSpecialCharac(TxtPartNo.Text, "ViewAll");
                    //int row = dt.Rows.Count;
                    //if (row > 0)
                    //{
                    //    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    //    {
                    //        flowgridinner.Rows.Add();
                    TxtInnPartNo.Text = TxtPartNo.Text;
                    TxtCustomerCode.Text = "Finished";
                    TxtInnPartName.Text = TxtPartName.Text;
                    //if (DtData1.Rows.Count >= 1)
                    //{
                    //    FillInnerGridRej(DtData1, "DtData1");
                    //}

                    //}
                    //BtnPreview.Enabled = true;
                    //}
                }
                else
                {
                    TblCtrlTeamFeasb.Visible = false;
                    InnerPanel.Visible = true;
                    lblPartNo.Visible = true;
                    lblCustCode.Visible = true;
                    lblpartname.Visible = true;
                    
                    TxtInnPartNo.Visible = true;
                    TxtCustomerCode.Visible = true;
                    TxtInnPartName.Visible = true;
                  
                    flowgridinner.Visible = true;
                    btnook.Visible = true;
                    BtnCancel1.Visible = true;
                    TxtInnPartNo.Text = TxtPartNo.Text;
                    TxtCustomerCode.Text = "Finished";
                    TxtInnPartName.Text = TxtPartName.Text;
                    DisplayEnquiryDetails();
                  
                }

            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillInnerGridRej(DataTable DataTab, string st)
        {
            try
            {
                
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        flowgridinner.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["PartNo"].ToString() == TxtInnPartNo.Text))
                            {
                                flowgridinner.Rows.Add();
                                TxtInnPartNo.Text = DataTab.Rows[inti]["PartNo"].ToString();
                                TxtInnPartName.Text = DataTab.Rows[inti]["PartName"].ToString();
                                TxtCustomerCode.Text = DataTab.Rows[inti]["CustCode"].ToString();

                                flowgridinner.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                                flowgridinner.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Characters"].ToString();
                                flowgridinner.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Specification"].ToString();
                                flowgridinner.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["TMinSign"].ToString();
                                flowgridinner.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["TolMinimum"].ToString();
                                flowgridinner.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TMaxSign"].ToString();
                                flowgridinner.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["TolMaximum"].ToString();
                                flowgridinner.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Seviority"].ToString();
                                flowgridinner.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MethOfInsp"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
          
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayEnquiryDetails()
        {

            flowgridinner.Rows.Clear();
            DataTable dt = BL.SelectSpecialCharac(TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text, "", "select");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    flowgridinner.Rows.Add();
                    TxtInnPartNo.Text = dt.Rows[i]["PartNo"].ToString();
                    TxtInnPartName.Text = dt.Rows[i]["PartName"].ToString();
                    TxtCustomerCode.Text = dt.Rows[i]["CustCode"].ToString();

                    flowgridinner.Rows[i].Cells[0].Value = dt.Rows[i]["Type"].ToString();
                    flowgridinner.Rows[i].Cells[1].Value = dt.Rows[i]["Characters"].ToString();
                    flowgridinner.Rows[i].Cells[2].Value = dt.Rows[i]["Specification"].ToString();
                    flowgridinner.Rows[i].Cells[3].Value = dt.Rows[i]["TMinSign"].ToString();
                    flowgridinner.Rows[i].Cells[4].Value = dt.Rows[i]["TolMinimum"].ToString();
                    flowgridinner.Rows[i].Cells[5].Value = dt.Rows[i]["TMaxSign"].ToString();
                    flowgridinner.Rows[i].Cells[6].Value = dt.Rows[i]["TolMaximum"].ToString();
                    flowgridinner.Rows[i].Cells[7].Value = dt.Rows[i]["Seviority"].ToString();
                    flowgridinner.Rows[i].Cells[8].Value = dt.Rows[i]["MethOfInsp"].ToString();
                }
            }

            //BtnPreview.Enabled = true;

            //else
            //{
            //    BtnPreview.Enabled = false;
            //}
            SW.SWRowHeaderNo(flowgridinner);
        }
       
                
         
            
        private void flowgridinner_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character");
                    FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck");
                    FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgridinner_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(flowgridinner, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (flowgridinner.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Character");
                        FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                        FrmV.Show(this);
                    }
                    else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck");
                        FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    flowgridinner.Rows.Insert(flowgridinner.CurrentRow.Index, DataGrid);
                }
                
                SW.SWRowHeaderNo(flowgridinner);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InnerDataDelF2(DataTable DT1, String OperCode, String RetItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtInnPartNo.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntGrnNo )) 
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

        private void btnook_Click(object sender, EventArgs e)
        {
             try
            {
                DataTable_Read();
                TblCtrlTeamFeasb.Visible = true;
                InnerPanel.Visible = false;
                lblPartNo.Visible = false;
                lblCustCode.Visible = false;
                lblpartname.Visible = false;
               
                TxtInnPartNo.Visible = false;
                TxtCustomerCode.Visible = false;
                TxtInnPartName.Visible = false;
              
                flowgridinner.Visible = false;
                btnook.Visible = false;
                BtnCancel1.Visible = false;
                    }
               
           catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        public void DataTable_Read()
        {
            try
            {
                InnerDataDel(DtData1);
                for (int i = 0; i < flowgridinner.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["PartNo"] = TxtPartNo.Text;
                    DRow1["PartName"] = TxtInnPartName.Text;
                    DRow1["CustCode"] = TxtCustomerCode.Text;
                 
                    DRow1["Type"] = Convert.ToString(flowgridinner.Rows[i].Cells[0].Value);
                    DRow1["Characters"] = Convert.ToString(flowgridinner.Rows[i].Cells[1].Value);
                    DRow1["Specification"] = Convert.ToString(flowgridinner.Rows[i].Cells[2].Value);
                    DRow1["TMinSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[3].Value);
                    DRow1["TolMinimum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[4].Value);
                    DRow1["TMaxSign"] = Convert.ToString(flowgridinner.Rows[i].Cells[5].Value);
                    DRow1["TolMaximum"] = Convert.ToDouble(flowgridinner.Rows[i].Cells[6].Value);
                    DRow1["Seviority"] = Convert.ToString(flowgridinner.Rows[i].Cells[7].Value);
                    DRow1["MethOfInsp"] = Convert.ToString(flowgridinner.Rows[i].Cells[8].Value);
                    DRow1["SINo"] = Convert.ToInt16(i + 1);
                    //DRow1["RowNo"] = Convert.ToInt16(GrdProcess.CurrentRow.Index) + 1;
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }
                flowgridinner.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void InnerDataDel(DataTable DT1)
        {
           
            try
            {
                int CurrentRow = GrdProcess.RowSel;
                string VntGrnNo;
                VntGrnNo = Convert.ToString(GrdProcess[CurrentRow, 1]);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string CategoryCode = Convert.ToString(flowgridinner.CurrentRow.Cells[0].Value);
                        string ItemCode = TxtPartNo.Text;

                        if ((DtData1.Rows[j - 1]["PartNo"].ToString() == TxtPartNo.Text) & (DtData1.Rows[j - 1]["CustCode"].ToString() == Convert.ToString(GrdProcess[CurrentRow, 1])))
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

        private void TxtCustomerCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdProcess_Click(object sender, EventArgs e)
        {
            if ((GrdProcess.ColSel == 4))
            {

                TblCtrlTeamFeasb.Visible = false;
                InnerPanel.Visible = true;
                lblPartNo.Visible = true;
                lblCustCode.Visible = true;
                lblpartname.Visible = true;
               
                TxtInnPartNo.Visible = true;
                TxtCustomerCode.Visible = true;
                TxtInnPartName.Visible = true;
             
                flowgridinner.Visible = true;
                btnook.Visible = true;
                BtnCancel1.Visible = true;
            }
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            TblCtrlTeamFeasb.Visible = true;
            InnerPanel.Visible = false;
            lblPartNo.Visible = false;
            lblCustCode.Visible = false;
            lblpartname.Visible = false;
          
            TxtInnPartNo.Visible = false;
            TxtCustomerCode.Visible = false;
            TxtInnPartName.Visible = false;
         
            flowgridinner.Visible = false;
            btnook.Visible = false;
            BtnCancel1.Visible = false;
            TxtPrepared.Text = MdlAuto.StrUserName;
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
          
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
           
        }

        private void btnook_Click_1(object sender, EventArgs e)
        {
            try
            {
                //if (BtnSubmit.Text == "&Submit")
                //{
                    DataTable_Read();
                //}
                    TblCtrlTeamFeasb.Visible = true;
                    InnerPanel.Visible = false;
                    lblPartNo.Visible = false;
                    lblCustCode.Visible = false;
                    lblpartname.Visible = false;

                    TxtInnPartNo.Visible = false;
                    TxtCustomerCode.Visible = false;
                    TxtInnPartName.Visible = false;

                    flowgridinner.Visible = false;
                    btnook.Visible = false;
                    BtnCancel1.Visible = false;
                
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnCancel1_Click_1(object sender, EventArgs e)
        {
            TblCtrlTeamFeasb.Visible = true;
            InnerPanel.Visible = false;
            lblPartNo.Visible = false;
            lblCustCode.Visible = false;
            lblpartname.Visible = false;
            
            TxtInnPartNo.Visible = false;
            TxtCustomerCode.Visible = false;
            TxtInnPartName.Visible = false;
           
            flowgridinner.Visible = false;
            btnook.Visible = false;
            BtnCancel1.Visible = false;
            TxtPrepared.Text = MdlAuto.StrUserName;
        }

        private void GrdProcess_Click_1(object sender, EventArgs e)
        {
            int CurrentRow = GrdProcess.RowSel;
            if ((GrdProcess.ColSel == 2))
            {
                TxtInnPartNo.Text = TxtPartNo.Text;
                TxtCustomerCode.Text = Convert.ToString(GrdProcess[CurrentRow, 1]);
                TxtInnPartName.Text = TxtPartName.Text;
                TblCtrlTeamFeasb.Visible = false;
                InnerPanel.Visible = true;
                lblPartNo.Visible = true;
                lblCustCode.Visible = true;
                lblpartname.Visible = true;
               
                TxtInnPartNo.Visible = true;
                TxtCustomerCode.Visible = true;
                TxtInnPartName.Visible = true;
              
                flowgridinner.Visible = true;
                btnook.Visible = true;
                BtnCancel1.Visible = true;

                if (StrAction == "Save")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdProcess[CurrentRow, 1])))
                    {
                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData1, "DtData1");
                        }
                    }
                }

                else if (StrAction == "Update")
                {
                    if (DtData1.Rows.Count >= 1)
                    {
                        String EntryNo = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;
                        DtData1 = BL.SelectSpecialCharac(EntryNo, "", "selectionProcess");
                        FillInnerGrid(DtData1, "DtData1");
                    }
                }
            }
        }


        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int CurrentRow = GrdProcess.RowSel;
                if (Convert.ToString(GrdProcess[CurrentRow, 1]) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        flowgridinner.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["PartNo"].ToString() == TxtPartNo.Text) & (DtData1.Rows[inti]["CustCode"].ToString() == Convert.ToString(GrdProcess[CurrentRow, 1])))
                            {
                                flowgridinner.Rows.Add();
                                TxtInnPartNo.Text = DataTab.Rows[inti]["PartNo"].ToString();
                                TxtInnPartName.Text = DataTab.Rows[inti]["PartName"].ToString();
                                TxtCustomerCode.Text = DataTab.Rows[inti]["CustCode"].ToString();

                                flowgridinner.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["Type"].ToString();
                                flowgridinner.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Characters"].ToString();
                                flowgridinner.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Specification"].ToString();
                                flowgridinner.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["TMinSign"].ToString();
                                flowgridinner.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["TolMinimum"].ToString();
                                flowgridinner.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["TMaxSign"].ToString();
                                flowgridinner.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["TolMaximum"].ToString();
                                flowgridinner.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Seviority"].ToString();
                                flowgridinner.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["MethOfInsp"].ToString();
                                intr += 1;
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

        private void TxtApprovedBy_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown_1(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SpecialCharacteristics");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void flowgridinner_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (flowgridinner.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("Character");
                    FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);
                }
                else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("MethodCheck");
                    FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void flowgridinner_KeyDown_1(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(flowgridinner, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (flowgridinner.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Character");
                        FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                        FrmV.Show(this);
                    }
                    else if (flowgridinner.CurrentCell.ColumnIndex == 8)
                    {
                        Callsearch("MethodCheck");
                        FrmView FrmV = new FrmView(this, "SpecialCharacteristics");
                        FrmV.Show(this);
                    }
                }
            if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    flowgridinner.Rows.Insert(flowgridinner.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(flowgridinner);
                }

                SW.SWRowHeaderNo(flowgridinner);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "SpecialCharacteristics");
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

