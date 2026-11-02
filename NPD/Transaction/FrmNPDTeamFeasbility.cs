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
    public partial class FrmNPDTeamFeasbility : Form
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

        public FrmNPDTeamFeasbility()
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
                        if (SW.SWFlxGridValidate(GrdTeamFeasb))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                GrdTeamFeasb.Rows.Count = 1;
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

                _intIncNo = SW.SWGetMaxCode("Tbl_NPDTeamFeasbilityHd", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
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
            if (chkFeasible.Checked == true)
            {
                Feasible = 1;
            }
            if (chkFeasible1.Checked == true)
            {
                Feasible1 = 1;
            }
            if (chkNotFeasible.Checked == true)
            {
                NotFeasible = 1;
            }



            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("Consideration", typeof(String)));
            DtData.Columns.Add(new DataColumn("YesNo", typeof(String)));


            for (int i = 0; i < GrdTeamFeasb.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["PartNo"] = TxtPartNo.Text;
                DRow["YesNo"] = Convert.ToString(GrdTeamFeasb[i + 1 , 2]);
                DRow["Consideration"] = Convert.ToString(GrdTeamFeasb[i + 1, 1]);
                //DRow["Remarks"] = Convert.ToString(GrdTeamFeasb.Rows[i].Cells[2].Value);
          
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;

                   }

            DtInsert = BL.NPDTeamFeasibility(TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text, txtAccYear.Text, TxtEntryDate.Text, TxtCustcode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text, TxtTargetDate.Text, TxtFeasibilityConsider.Text,
                                                  Feasible, Feasible1, NotFeasible, DtAllocate, Type, TmpInc,TxtLocationCode.Text,TxtApproved.Text,TxtPrepared.Text);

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
                    GrdFill();
                    TxtPrepared.Text = MdlAuto.StrUserName;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            
        }

        private void FillGrid()
        {
            GrdSTeamFeasb.Rows.Count = 1;
            DataSet DS = new DataSet();
            DS = BL.SelectNPDTeamFeasibility("", "Fill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSTeamFeasb.Rows.Add();
                    GrdSTeamFeasb[i + 1 , 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSTeamFeasb[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdSTeamFeasb[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdSTeamFeasb[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSTeamFeasb[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "Part":
                        SW.SWComSearch("Select distinct a.PartNo,a.PartName,a.CustCode,b.CustomerName from Tbl_NETGHD A,Tbl_CustomerHt b where a.CustCode=b.CustomerCode and a.PartNo not in (select distinct c.PartNo from Tbl_NPDTeamFeasbilityHd c Where a.PartNo=c.PartNo)", "Part", "a.PartNo", "a.PartName", this, "where", "Part No", "Part Name", "Asc", "a.CustCode", "Customer Code", "b.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("select distinct EntryNo,EntryDate,CustomerName,PartNo,PartName from Tbl_NPDTeamFeasbilityHd", "EntryNo", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Asc", "CustomerName", "Customer Name", "PartNo", "Part No", "PartName", "Part Name", "", "", "", "", "", 0, "");
                        break;
                    //case "Customer":
                    //    SW.SWComSearch("select CustomerCode,CustomerName from Tbl_Customer", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        break;
                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    //case "Customer":
                    //    TxtCustcode.Text = FrmView.listvar;
                    //    TxtCustName.Text = FrmView.ListSubVar;
                    //    break;
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "ApprovedBy":
                        TxtApproved.Text = FrmView.ListSubVar;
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
            DS = BL.SelectNPDTeamFeasibility(EntryNo, "SelectHd");
            if (DS.Tables[0].Rows.Count > 0)
            {
                
               // TxtEntryNo.Text = DS.Tables[0].Rows[0]["EntryNo"].ToString();
                TxtPrepared.Text = DS.Tables[0].Rows[0]["PreparedBy"].ToString();
                TxtApproved.Text = DS.Tables[0].Rows[0]["ApprovedBy"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtEntryDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"]).ToString("dd/MM/yyyy");
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                if (Convert.ToString(DS.Tables[0].Rows[0]["ProjectCompltnTarget"]) != "")
                {
                    TxtTargetDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ProjectCompltnTarget"]).ToString("dd/MM/yyyy");
                }
                else
                {
                    TxtTargetDate.Text = "";
                }
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();

                TxtFeasibilityConsider.Text = DS.Tables[0].Rows[0]["FeasibilityConsiderations"].ToString();

                if (DS.Tables[0].Rows[0]["Feasible"].ToString() == "1")
                {
                    chkFeasible.Checked = true;
                }
                if (DS.Tables[0].Rows[0]["Feasible1"].ToString() == "1")
                {
                    chkFeasible1.Checked = true;

                }
                if (DS.Tables[0].Rows[0]["NotFeasible"].ToString() == "1")
                {
                    chkNotFeasible.Checked = true;

                }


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
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }


        public void DisplayDtTable(String EntryNo)
        {
            try
            {
               // string str = Convert.ToString(GrdCustEntry.CurrentRow.Cells[0].Value);
                DataSet DS = new DataSet();
                DS = BL.SelectNPDTeamFeasibility(EntryNo, "SelectDt");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    
                    for (int i = 0; i < row; i++)
                    {
                        GrdTeamFeasb.Rows.Add();
                        GrdTeamFeasb[i + 1, 2] = DS.Tables[0].Rows[i]["YesNo"].ToString();
                        GrdTeamFeasb[i + 1, 1] = DS.Tables[0].Rows[i]["Consideration"].ToString();
                        
                 
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(GrdTeamFeasb);
        }



        private void GrdSTeamFeasb_CellContentClick(object sender, DataGridViewCellEventArgs e)
        
        {
            //try
            //{
            //    if (Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdSTeamFeasb.CurrentCell.ColumnIndex == 5)
            //        {
            //           // FrmTeamFeasbility_Activated("", e);
            //            StrAction = "Update";
            //            BtnSubmit.Text = "&Update";
            //            String[] Sps = Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value).Split('/');
            //          //  TxtEntryNo.Text = Sps[0];
            //         //   txtAccYear.Text = Sps[1];
            //        //    String[] Sps = Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value).Split('/');
            //            TxtEntryNo.Text = Sps[0].Substring(Sps[0].Length - 5, 5); ;
            //            DisplayHeaderTable(Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value));
            //            DisplayDtTable(Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value));
            //            TblCtrlTeamFeasb.SelectedTab = Add;

            //            SW.SWFormButtonStatus(this, "Update");
            //        }
            //        else if (GrdSTeamFeasb.CurrentCell.ColumnIndex == 6)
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
            //                DeleteDtData = BL.DeleteNPDTeamFeasibility(Convert.ToString(GrdSTeamFeasb.CurrentRow.Cells[0].Value), "Delete");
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
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }

        private void GrdSTeamFeasb_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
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
                SW.SetFunctionalrights("NPD", "Team Feasibility");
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
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                    CodeGen();
                    GrdTeamFeasb.Rows.Count = 1;
                    GrdTeamFeasb.Rows.Count = 2;
                    GrdFill();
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
                //SW.SWGridColor(GrdTeamFeasb);
               

                //SW.SWGridColor(GrdSTeamFeasb);
                

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
                CodeGen();

                GrdTeamFeasb.Rows.Count = 1;
                GrdTeamFeasb.Rows.Count = 2;
                DataSet DS = new DataSet();
                DS = BL.SelectNPDTeamFeasibility("", "FillDetails");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdTeamFeasb.Rows.Add();
                        GrdTeamFeasb[i + 1, 1] = DS.Tables[0].Rows[i]["TFCName"].ToString();
                    }
                }
                SW.SWRowHeaderNoComp(GrdTeamFeasb);
                SW.SWRowHeaderNoComp(GrdSTeamFeasb);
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
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Customer");
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Customer");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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

                //label3.Visible = false;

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                    //label3.Visible = true;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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

                    GrdSTeamFeasb.Rows.Count = 1;
                    DataSet DS = new DataSet();
                    string Search = Convert.ToString(TxtSEntryNo.Text);
                    DS = BL.SelectNPDTeamFeasibility(Search, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSTeamFeasb.Rows.Add();
                            GrdSTeamFeasb[i + 1, 1] = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSTeamFeasb[i + 1, 2] = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSTeamFeasb[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdSTeamFeasb[i + 1, 4] = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSTeamFeasb[i + 1, 5] = DS.Tables[0].Rows[i]["PartName"].ToString();

                        }
                    }
                }
                SW.SWRowHeaderNoComp(GrdSTeamFeasb);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //private void DTP2_ValueChanged(object sender, EventArgs e)
        //{
        //    TxtTargetDate.Text = Convert.ToDateTime((TxtTargetDate.Text)).ToString("dd/MM/yyyy");
        //}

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

            //    if (GrdTeamFeasb.RowCount > 1)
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
            //        SW.STRowDelete(GrdTeamFeasb);
            //    }
            //    if (e.KeyCode == Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdTeamFeasb.Rows.Insert(GrdTeamFeasb.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdTeamFeasb);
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
            SW.SWRowHeaderNoComp(GrdTeamFeasb);
        }

        private void GrdTeamFeasb_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdTeamFeasb);
        }

        private void TblCtrlTeamFeasb_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {

                if (TblCtrlTeamFeasb.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                   
                    GrdTeamFeasb.Rows.Count = 1;
                    CodeGen();
                    //GrdFill();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {

                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        GrdTeamFeasb.Rows.Count = 1;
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
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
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
                        SW.SWDate(keyascii, TxtTargetDate);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "NPDTeamFeasibilty");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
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

        private void GrdTeamFeasb_KeyDown_1(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (GrdTeamFeasb.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdTeamFeasb);
                    SW.SWRowHeaderNocomp(GrdTeamFeasb);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdTeamFeasb);
                SW.SWRowHeaderNocomp(GrdTeamFeasb);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdTeamFeasb, GrdTeamFeasb.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdTeamFeasb);
            }
        }

        private void GrdSTeamFeasb_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdSTeamFeasb.MouseRow > 0)
                {
                    int CurrentRow = GrdSTeamFeasb.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]) != "" || Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]) != null)
                        {
                            if (GrdSTeamFeasb.ColSel == 6)
                            {
                                SW.SetFunctionalrights("NPD", "Team Feasibility");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);

                                TblCtrlTeamFeasb.SelectedTab = Add;
                                SW.SWFormButtonStatus(this, "Update");
                                GrdSTeamFeasb.Col = 1;
                                TxtPrepared.Text = MdlAuto.StrUserName;
                            }
                            else if (GrdSTeamFeasb.ColSel == 7)
                            {
                                SW.SetFunctionalrights("NPD", "Team Feasibility");
                                StrAction = "Delete";
                                GrdSTeamFeasb.Col = 1;
                                string SchNo = Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                //if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                //{
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDTeamFeasibility(Convert.ToString(GrdSTeamFeasb[CurrentRow, 1]), "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        GrdSTeamFeasb.Rows.Count = 1;
                                        GrdSTeamFeasb.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPrepared.Text = MdlAuto.StrUserName;
                                            //int Row = GrdSTeamFeasb.Row;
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
        private void GrdFill()
        {
            DataSet DS = new DataSet();
            DS = BL.SelectNPDTeamFeasibility("", "FillDetails");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdTeamFeasb.Rows.Add();
                    GrdTeamFeasb[i + 1, 1] = DS.Tables[0].Rows[i]["TFCName"].ToString();
                }
            }
            SW.SWRowHeaderNoComp(GrdTeamFeasb);
            SW.SWRowHeaderNoComp(GrdSTeamFeasb);
        }
        private void chkNotFeasible_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void TxtApproved_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDTeamFeasibilty");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApproved_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    FrmView fv = new FrmView(this, "NPDTeamFeasibilty");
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

