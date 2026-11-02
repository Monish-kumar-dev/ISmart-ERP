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
    public partial class FrmTimingPlan : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();        
        String StrAction, ErrorResult, TmpInc;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();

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

        public FrmTimingPlan()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmTimingPlan_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("TS", "Timing Plan");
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
                    DtData.Rows.Clear();
                    GrdTimePlan.Rows.Clear();
                    SW.SWCntrlsClear(this);
                   // CodeGen();
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FillGrid();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmTimingPlan_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GrdTimePlan);
                SW.SWRowHeaderNo(GrdTimePlan);

                SW.SWGridColor(GrdSTimePlan);
                SW.SWRowHeaderNo(GrdSTimePlan);

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // CodeGen();
                FillGrid();
                TxtLocationCode.Focus();
               // TxtCustcode.Focus();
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
                _intIncNo = SW.SWGetMaxCode("Tbl_NPDTimingPlanHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void FrmTimingPlan_KeyPress(object sender, KeyPressEventArgs e)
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
           // string com1 = TxtLocationCode.Text + "/" + TxtLocationName .Text + "/"+ txtAccYear.Text;
            string com = TxtLocationCode.Text + "" + TxtEntryNo.Text + "/" + txtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Activities", typeof(string)));
            DtData.Columns.Add(new DataColumn("StartDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinishedDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("Month", typeof(string)));
            DtData.Columns.Add(new DataColumn("Respn", typeof(string)));
            DtData.Columns.Add(new DataColumn("Status", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));

            for (int i = 0; i < GrdTimePlan.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
               // DRow["LocationCode"] = Convert.ToString(com1);
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["Activities"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[0].Value);
                //DRow["StartDate"] = Convert.ToDateTime(GrdTimePlan.Rows[i].Cells[1].Value).ToString("dd/MM/yyyy");
                //DRow["FinishedDate"] = Convert.ToDateTime(GrdTimePlan.Rows[i].Cells[2].Value).ToString("dd/MM/yyyy");
                DRow["StartDate"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[1].Value);
                DRow["FinishedDate"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[2].Value);
                DRow["Month"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[3].Value);
                DRow["Respn"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[4].Value);
                DRow["Status"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[5].Value);
                DRow["Remarks"] = Convert.ToString(GrdTimePlan.Rows[i].Cells[6].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //TxtEntryNo.Text + '/' + txtAccYear.Text
            //TxtEntryNo.Text + TxtLocationCode.Text + "/" + TxtLocationName .Text+"/" + txtAccYear.Text
            DtInsert = BL.TimingPlan(TxtLocationCode.Text + "" + TxtEntryNo.Text + "/" + txtAccYear.Text, TxtEntryDate.Text, txtAccYear.Text, TxtEntryNo.Text, TxtCustcode.Text, TxtCustName.Text, TxtPartNo.Text, TxtPartName.Text,
                       TxtRevisionNo.Text,TxtReviewedOn .Text ,TxtNextReview.Text ,TxtTargetDate.Text,
                       SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,TxtLocationCode .Text );

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdTimePlan.Rows.Clear();
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }


        private void FillGrid()
        {
            GrdSTimePlan.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectTimePlan("", "EditFill");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdSTimePlan.Rows.Add();
                   
                    GrdSTimePlan.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdSTimePlan.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdSTimePlan.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    GrdSTimePlan.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                    GrdSTimePlan.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdSTimePlan);
            
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location ", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "TimePlan":
                        SW.SWComSearch("select distinct EntryNo,EntryDate,CustomerName,PartNo,PartName from Tbl_TimingPlanHd", "TimePlan", "EntryNo", "EntryDate", this, "", "Entry No", "Entry Date", "Desc", "CustomerName", "Customer Name", "PartNo", "Part No", "PartName", "Part Name", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Part":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName from Tbl_CustItemDt as a,Tbl_ItemHd as b  where  a.ItemCode=b.ItemCode", "Part", "a.ItemCode", "a.ItemName", this, "where", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode .Text = FrmView.listvar;
                        TxtLocationName .Text = FrmView.ListSubVar;
                        TxtPartNo.Focus();
                        break;
                    case "TimePlan":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    case "Customer":
                        TxtCustcode.Text = FrmView.listvar;
                        TxtCustName.Text = FrmView.ListSubVar;
                        TxtPartNo.Focus();
                        break;


                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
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
            DS = BL.SelectTimePlan(EntryNo, "SelectHd");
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
                TxtCustcode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                txtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                TxtPartNo.Text = DS.Tables[0].Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Tables[0].Rows[0]["PartName"].ToString();
                TxtRevisionNo.Text = DS.Tables[0].Rows[0]["RevisionNo"].ToString();
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                if (Convert.ToString(DS.Tables[0].Rows[0]["ReviewedOn"]) == "")
                {
                    TxtReviewedOn.Text = "";
                }
                else
                {
                    TxtReviewedOn.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["ReviewedOn"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["NextReview"]) == "")
                {
                    TxtNextReview.Text = "";
                }
                else
                {
                    TxtNextReview.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["NextReview"]).ToString("dd/MM/yyyy");
                }
                if (Convert.ToString(DS.Tables[0].Rows[0]["TargetDate"]) == "")
                {
                    TxtTargetDate.Text = "";
                }
                else
                {
                    TxtTargetDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["TargetDate"]).ToString("dd/MM/yyyy");
                }
            }
        }

        public void DisplayDtTable(String EntryNo)
        {
            DataSet DS = new DataSet();
            DS = BL.SelectTimePlan(EntryNo, "SelectDt");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdTimePlan.Rows.Add();
                    GrdTimePlan.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["Activities"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[i]["StartDate"]) == "")
                    {
                        GrdTimePlan.Rows[i].Cells[1].Value = "";
                    }
                    else
                    {
                        GrdTimePlan.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["StartDate"]).ToString("dd/MM/yyyy");
                    }
                    if (Convert.ToString(DS.Tables[0].Rows[i]["FinishedDate"]) == "")
                    {
                        GrdTimePlan.Rows[i].Cells[2].Value = "";
                    }
                    else
                    {
                        GrdTimePlan.Rows[i].Cells[2].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["FinishedDate"]).ToString("dd/MM/yyyy");
                    }

                    GrdTimePlan.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Month"].ToString();
                    GrdTimePlan.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Respn"].ToString();
                    GrdTimePlan.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["Status"].ToString();
                    GrdTimePlan.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                }
            }
        }

        private void GrdSTimePlan_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                if (Convert.ToString(GrdSTimePlan.CurrentRow.Cells[1].Value) != "")
                {
                    if (GrdSTimePlan.CurrentCell.ColumnIndex == 5)
                    {
                        FrmTimingPlan_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value);
                        TxtEntryNo.Text = Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value);
                        string[] no = sp.Split('/');
                        TxtEntryNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        txtAccYear.Text = Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value);
                        //TxtLocationName .Text= 

                        DisplayHeaderTable(Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value));
                        //TbReturn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        // TbReturn.Focus();

                        //DisplayHeaderTable(Convert.ToString(GrdSTimePlan.CurrentRow.Cells[0].Value));
                        //DisplayDtTable(Convert.ToString(GrdSTimePlan.CurrentRow.Cells[0].Value));
                        TblCtrlTimingPlan.SelectedTab = Add;

                        SW.SWFormButtonStatus(this, "Update");
                    }
                
                else if (GrdSTimePlan.CurrentCell.ColumnIndex == 6)
                {
                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        String StrDeleteErrorResult;
                        DataTable DeleteDtData = new DataTable();
                        DeleteDtData = BL.DeleteTimePlan(Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value), "Delete");
                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                        if (StrDeleteErrorResult == "547")
                        {
                            MessageBox.Show("Referance Key Error", SW.strCompanyName);
                        }
                        else if (StrDeleteErrorResult == "No Error")
                        {
                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        else
                        {
                            MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                        }
                        FillGrid();
                        TxtSEntryNo.Clear();
                    }

                }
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
            
                 



            
        
        
#region"commented"
              //if (SW.ChkReverseData("", "Tbl_TimingPlanHd", "EntryNo", Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value), "CustomerCode", "1", ""))
              //          {

              //              if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
              //              {
              //                  String StrDeleteErrorResult;
              //                  DataTable DeleteDtData = new DataTable();
              //                  DeleteDtData = BL.DeleteTimePlan(Convert.ToString(GrdSTimePlan.CurrentRow.Cells["EntryNo"].Value), "Delete");
              //                  StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
              //                  if (StrDeleteErrorResult == "547")
              //                  {
              //                      MessageBox.Show("Referance Key Error", SW.strCompanyName);
              //                  }
              //                  else if (StrDeleteErrorResult == "No Error")
              //                  {
              //                      MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
              //                      //TxtSGrnNo.Clear();
              //                      FillGrid();
              //                  }
              //                  else
              //                  {
              //                      MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
              //                  }
              //              }
              //          }
              //      }
#endregion
        private void FrmTimingPlan_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
               // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Timing Plan", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
               // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Timing Plan", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("TimePlan");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("TimePlan");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("TimePlan");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                FrmV.ShowDialog(this);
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
                    GrdSTimePlan.Rows.Clear();
                    DataSet DS = new DataSet();
                    DS = BL.SelectTimePlan(FrmView.listvar, "SelectHd");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdSTimePlan.Rows.Add();
                            GrdSTimePlan.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdSTimePlan.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdSTimePlan.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                            GrdSTimePlan.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdSTimePlan.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                        }
                    }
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
                label19.Visible = true;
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
                label19.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TblCtrlTimingPlan_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlTimingPlan.SelectedTab.Text == "Edit")
                {
                    GrdTimePlan.Rows.Clear();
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
                        GrdTimePlan.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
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
                TxtSEntryNo.Clear();
                FillGrid();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSTimePlan_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSTimePlan);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSTimePlan_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSTimePlan);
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
                //TxtEntryDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtReviewedOn.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtNextReview.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTargetDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEntryDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtEntryDate);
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

        private void TxtReviewedOn_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtReviewedOn);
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

        private void TxtNextReview_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtNextReview);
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
                        if (SW.SWGridValidate(GrdTimePlan))
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                FillGrid();
                                CodeGen();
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

        private void GrdTimePlan_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdTimePlan);
        }

        private void GrdTimePlan_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdTimePlan);
        }

        private void TxtCustcode_DoubleClick(object sender, EventArgs e)
        {
           
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                        FrmV.Show(this);
                    }
            //    }
                else
                {
                  //  MessageBox.Show("Location Should not be Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustcode_Enter(object sender, EventArgs e)
        {
            label23.Visible = true;
        }

        private void TxtCustcode_Leave(object sender, EventArgs e)
        {
            try
            {

                label23.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }

        private void TxtCustcode_KeyDown(object sender, KeyEventArgs e)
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                            FrmV.Show(this);
                        }
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
          //      }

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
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

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
         
            try
            {
                //if (TxtLocationCode.Text != "")
                //{
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Part");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                        FrmV.Show(this);
                    }
            //    }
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

        private void TxtPartNo_Enter(object sender, EventArgs e)
        {
            label25.Visible = true;
        }

        private void TxtPartNo_Leave(object sender, EventArgs e)
        {
            try
            {

                label25.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            //lblhelp2.Visible = false;
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                            FrmV.Show(this);
                        }
                 //   }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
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

        private void TxtRevisionNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtRevisionNo.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTimePlan_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                if (GrdTimePlan.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTimePlan_CellLeave(object sender, DataGridViewCellEventArgs e)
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

        private void GrdTimePlan_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
             if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdTimePlan);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdTimePlan.Rows.Insert(GrdTimePlan.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdTimePlan);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdTimePlan_CellContentClick(object sender, DataGridViewCellEventArgs e)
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

        #region"LocationEvents"
        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {

            try
            {
                label22.Visible = true;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "TimingPlan");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                label22.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        #endregion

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

        private void GrdSTimePlan_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdSTimePlan);
        }

      

      

     

      

    }
}

