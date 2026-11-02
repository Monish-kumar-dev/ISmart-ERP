using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class TaskEntry : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, StrErrorResult;
        int IntIncNo;
        DataTable dt = new DataTable();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        string po, FlagType;
        string data ="";

        public TaskEntry(string EntryNo = "")
        {
            
            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(EntryNo))
            {
                data = "1";
                StrAction = "Update";
                Btnsubmit.Text = "&Update";
                tbTaskEntry.TabPages.Remove(Edit);
                string sp = (Convert.ToString(EntryNo));
                string[] sps;
                po = EntryNo;
                sps = sp.Split("/".ToCharArray());
                txtEntryNo.Text = sps[0].ToString().Substring(0, 5);
                txtAccountYear.Text = sps[1];
                DisplayHeaderTableNew(EntryNo);
                DisplayDtTable(FlagType,EntryNo);
                ChkRevisionNo.Visible = true;
                ChkRevisionNo.Checked = true;
                this.FlxTaskEntry.Cols[2].AllowEditing = false;
                this.FlxTaskEntry.Cols[3].AllowEditing = false;
                this.FlxTaskEntry.Cols[4].AllowEditing = false;
                this.FlxTaskEntry.Cols[5].AllowEditing = false;
                this.FlxTaskEntry.Cols[6].AllowEditing = false;
                this.FlxTaskEntry.Cols[11].AllowEditing = false;
                
            }
        }

        public void call()
        {
            StrAction = "Update";
            Btnsubmit.Text = "&Update";
        }

        private void CodeGen()
        {
            txtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            IntIncNo = SW.SWGetMaxCode1("Tbl_TaskEntryHd", "IncNo", "AccountYear", SWOT_MFG.MdlAuto.StrAccYear, "", "");
            txtEntryNo.Text = Convert.ToString(String.Format("{0:D5}", IntIncNo));
            txtAccountYear.Text = Convert.ToString(SW.STGenAccYear().ToString());        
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
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = txtEntryNo.Text + '/' + txtAccountYear.Text;
            
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmpCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("EmpName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Designation", typeof(string)));
            DtData.Columns.Add(new DataColumn("Department", typeof(string)));
            DtData.Columns.Add(new DataColumn("WorkDetails", typeof(string)));
            DtData.Columns.Add(new DataColumn("AssignDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("TargetDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("FinishedDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("WorkPriority", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("CheckClose", typeof(int)));
            DtData.Columns.Add(new DataColumn("WorkStatus", typeof(string)));
            DtData.Columns.Add(new DataColumn("DueDays", typeof(string)));
            
            for (int i = 0; i < FlxTaskEntry.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["EmpCode"] = Convert.ToString(FlxTaskEntry[i + 1, 2]);
                DRow["EmpName"] = Convert.ToString(FlxTaskEntry[i + 1, 3]);
                DRow["Designation"] = Convert.ToString(FlxTaskEntry[i + 1, 4]);
                DRow["Department"] = Convert.ToString(FlxTaskEntry[i + 1, 5]);
                DRow["WorkDetails"] = Convert.ToString(FlxTaskEntry[i + 1, 6]);
                DRow["AssignDate"] = Convert.ToString(FlxTaskEntry[i + 1, 11]);
                DRow["TargetDate"] = Convert.ToString(FlxTaskEntry[i + 1, 12]);
                DRow["FinishedDate"] = Convert.ToString(FlxTaskEntry[i + 1, 13]);
                DRow["WorkPriority"] = Convert.ToString(FlxTaskEntry[i + 1, 14]);
                DRow["Remarks"] = Convert.ToString(FlxTaskEntry[i + 1, 15]);
                DRow["CheckClose"] = Convert.ToInt32(FlxTaskEntry[i + 1, 16]);
                DRow["WorkStatus"] = Convert.ToString(FlxTaskEntry[i + 1, 17]);
                DRow["DueDays"] = Convert.ToString(FlxTaskEntry[i + 1, 18]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //if (ChkRevisionNo.Checked == false)
            //{
            //    ChkRevisionNo.Text = "0";
            //}
            //else
            //{
            //    ChkRevisionNo.Text = "1";
            //}

            string RevFlag = "";
            if (ChkRevisionNo.Checked == true)
            {
                RevFlag = "1";
            }
            else
            {
                RevFlag = "0";
            }

            dt = BL.TaskEntry(com.ToString(), txtAccountYear.Text, txtEntryDate.Text, cmbTaskType.Text, txtEntryNo.Text.ToString().Substring(0, 5), DtAllocate, FlagType, txtRevNo.Text, RevFlag, txtRevDate.Text);
            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("TaskEntry" + " " + com + " " + "" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Task", "TaskEntry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FlxTaskEntry.Rows.Count = 1;               
                txtEntryDate.Clear();
                cmbTaskType.SelectedIndex = -1;
                
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";

            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Task", "TaskEntry");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxTaskEntry.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                Btnsubmit.Text = "&Submit";
                StrAction = "Save";
                txtEntryDate.Clear();
                txtEntryNo.Clear();
                txtAccountYear.Clear();
                cmbTaskType.SelectedIndex = -1;
                CodeGen();
            }
        }

        private void TaskEntry_Load(object sender, EventArgs e)
        {
            try
            {
                
                SW.SetFunctionalrights("Task", "TaskEntry");
                SW.SWRowHeaderNocomp(FlxTaskEntry);      
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                dtp.Enabled = true;
                if (data != "1")
                {
                    CodeGen();
                    FillGrid();
                }
                else
                {
                    //FillGrid1();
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

        public void DisplayHeaderTable(string FlagType)
        {
            //string EntryNo = Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value);
            //int CurrentRow = TaskEntryEdit.Row;         
            //DataTable dt = new DataTable();
            //dt = BL.TaskEntrySelect("SelectHd", EntryNo);
            //if (dt.Rows.Count > 0)
            //{
            //    txtEntryNo.Text = EntryNo.ToString();
            //    txtEntryDate.Text = (Convert.ToDateTime(dt.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
            //    cmbTaskType.Text = dt.Rows[0]["TaskType"].ToString();
                
            //}  
             //if (FlxTaskEntry.MouseRow > 0 && FlxTaskEntry.MouseCol > 0)
          
            con = SW.SwotConnection();
            con.Open();
            string EntryNo = Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value);
            cmd = new SqlCommand("USPS_TaskEntry", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@EntryNo", EntryNo);
            cmd.Parameters.AddWithValue("@FlagType", "SelectHd");
            TheReader = cmd.ExecuteReader();
            while (TheReader.Read())
            {

                txtEntryNo.Text = EntryNo.Substring(0, 5);
                txtAccountYear.Text = TheReader["AccountYear"].ToString();
                txtEntryDate.Text = Convert.ToDateTime(TheReader["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                cmbTaskType.Text = TheReader["TaskType"].ToString();
               
              
            }
        }
        public void DisplayHeaderTableNew(string EntryNo)
        {
          

            con = SW.SwotConnection();
            con.Open();
           // int selectedRow = TaskEntryEdit.Row;
           // string EntryNo = Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value);
            cmd = new SqlCommand("USPS_TaskEntry", con);
            cmd.CommandType = CommandType.StoredProcedure;
            cmd.Parameters.AddWithValue("@EntryNo", EntryNo);
            cmd.Parameters.AddWithValue("@FlagType", "SelectRevHd");
            TheReader = cmd.ExecuteReader();
            while (TheReader.Read())
            {

                txtEntryNo.Text = EntryNo.Substring(0, 5);
                txtAccountYear.Text = TheReader["AccountYear"].ToString();
                txtEntryDate.Text = Convert.ToDateTime(TheReader["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                cmbTaskType.Text = TheReader["TaskType"].ToString();
                txtRevNo.Text = TheReader["RevNo"].ToString();
                txtRevDate.Text = Convert.ToDateTime(TheReader["RevDate"].ToString()).ToString("dd/MM/yyyy");


            }
        }

        public void DisplayDtTable(string FlagType, string EntryNo)
        {

            //int CurrentRow = TaskEntryEdit.Row;
            FlxTaskEntry.Rows.Count = 1;
            DataTable dt = new DataTable();
            dt = BL.TaskEntrySelect("SelectDt", EntryNo);
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxTaskEntry.Rows.Add();
                    FlxTaskEntry[i + 1, 2] = dt.Rows[i]["EmpCode"].ToString();
                    FlxTaskEntry[i + 1, 3] = dt.Rows[i]["EmpName"].ToString();
                    FlxTaskEntry[i + 1, 4] = dt.Rows[i]["Designation"].ToString();
                    FlxTaskEntry[i + 1, 5] = dt.Rows[i]["Department"].ToString();
                    FlxTaskEntry[i + 1, 6] = dt.Rows[i]["WorkDetails"].ToString();
                    FlxTaskEntry[i + 1, 11] = Convert.ToDateTime(dt.Rows[i]["AssignDate"].ToString());
                    FlxTaskEntry[i + 1, 12] = Convert.ToDateTime(dt.Rows[i]["TargetDate"].ToString());
                    FlxTaskEntry[i + 1, 13] = Convert.ToDateTime(dt.Rows[i]["FinishedDate"].ToString());
                    FlxTaskEntry[i + 1, 14] = dt.Rows[i]["WorkPriority"].ToString();
                    FlxTaskEntry[i + 1, 15] = dt.Rows[i]["Remarks"].ToString();
                    FlxTaskEntry[i + 1, 16] = Convert.ToInt32(dt.Rows[i]["CheckClose"]);
                    FlxTaskEntry[i + 1, 17] = dt.Rows[i]["WorkStatus"].ToString();
                    FlxTaskEntry[i + 1, 18] = dt.Rows[i]["DueDays"].ToString();
                }
                SW.SWRowHeaderNocomp(FlxTaskEntry);
            }
        }

        private void Btnsubmit_Click(object sender, EventArgs e)
        {
            try
            {              
                if (Btnsubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                   
                }
         
                if (SW.ValidateForm(this))
                {
                    //if (SW.SWFlxGridValidate(FlxTaskEntry))
                    //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                        }
                    //}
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

        private void FillGrid()
        {

            TaskEntryEdit.Rows.Clear();
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("select a.EntryNo,a.EntryDate,a.EmpCode from(select b.EntryNo,b.EntryDate,a.EmpCode from Tbl_TaskEntryDt a,Tbl_TaskEntryHd b where a.EntryNo=b.EntryNo)as a Order By a.EntryNo Desc", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    TaskEntryEdit.Rows.Add();
                    TaskEntryEdit.Rows[row].Cells[0].Value = TheReader["EntryNo"].ToString();
                    TaskEntryEdit.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                    TaskEntryEdit.Rows[row].Cells[2].Value = TheReader["EmpCode"].ToString();

                    row += 1;
                }
            }
            //TaskEntryEdit.Rows.Count = 1;
            //con = SW.SwotConnection();
            //con.Open();
            //cmd = new SqlCommand("select b.EntryNo,b.EntryDate,a.EmpCode,a.EmpName from Tbl_TaskEntryDt a,Tbl_TaskEntryHd b where a.EntryNo=b.EntryNo Order By b.EntryNo Desc", con);
            //TheReader = cmd.ExecuteReader();
            //int row = 0;
            //if (TheReader.HasRows)
            //{
            //    while (TheReader.Read())
            //    {
            //        for (int i = 0; i < row; i++)
            //        {
            //            TaskEntryEdit.Rows.Add();
            //            TaskEntryEdit[i + 1, 1] = TheReader["EntryNo"].ToString();
            //            TaskEntryEdit[i + 1, 2] = Convert.ToDateTime(TheReader["EntryDate"].ToString()).ToString("dd/MM/yyyy");
            //            TaskEntryEdit[i + 1, 3] = TheReader["EmpCode"].ToString();
            //            TaskEntryEdit[i + 1, 4] = TheReader["EmpName"].ToString();
            //        }
            //        row += 1;
            //    }
            //}
        }

        //private void FillGrid1()
        //{
        //    //string com = txtEntryNo.Text + '/' + txtAccountYear.Text;
        //    DataTable dt = new DataTable();
        //    dt = BL.TaskEntrySelect1("ShowAll");
        //    if (dt.Rows.Count > 0)
        //    {
        //        TaskEntryEdit.DataSource = dt;
        //        SW.SWRowHeaderNocomp(TaskEntryEdit);
        //    }
        //    else
        //    {
        //        TaskEntryEdit.DataSource = dt;
        //        TaskEntryEdit.Refresh();
        //    }

        //}
        private void FillGrid1()
        {

           // FlxTaskEntry.Rows.Count = 1;
            con = SW.SwotConnection();
            con.Open();
            cmd = new SqlCommand("select a.EntryNo,a.EntryDate,a.EmpCode from(select b.EntryNo,b.EntryDate,a.EmpCode from Tbl_TaskEntryDt a,Tbl_TaskEntryHd b where a.EntryNo=b.EntryNo)as a Order By a.EntryNo Desc", con);
            TheReader = cmd.ExecuteReader();
            int row = 0;
            if (TheReader.HasRows)
            {
                while (TheReader.Read())
                {
                    TaskEntryEdit.Rows.Add();
                    TaskEntryEdit.Rows[row].Cells[0].Value = TheReader["EntryNo"].ToString();
                    TaskEntryEdit.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                    TaskEntryEdit.Rows[row].Cells[2].Value = TheReader["EmpCode"].ToString();

                    row += 1;
                }
            }
          
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TaskEntryEdit.Rows.Clear();
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
                TaskEntryEdit.Focus();
            }
        }


        private void tbTaskEntry_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbTaskEntry.SelectedTab.Text == "Edit")
                {
                    //SW.SWCntrlsClear(this);
                    //FillGrid();
                    //StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        StrAction = "Save";
                        SW.SWCntrlsClear(this);
                        FlxTaskEntry.Rows.Count = 1;
                        CodeGen();
                    }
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

        //private void TaskEntryEdit_AfterSort(object sender, SortColEventArgs e)
        //{
        //    SW.SWRowHeaderNocomp(TaskEntryEdit);
        //    TaskEntryEdit.Select(1, 1);
        //}

        //private void TaskEntryEdit_MouseClick(object sender, MouseEventArgs e)
        //{
        //    int CurrentRow = TaskEntryEdit.Row;

        //    if (TaskEntryEdit.MouseRow > 0)
        //    {
        //        if (CurrentRow >= 1)
        //        {
        //            if (Convert.ToString(TaskEntryEdit[CurrentRow, 2]) != "")
        //            {
        //                if (TaskEntryEdit.ColSel == 5)
        //                {
        //                    SW.SetFunctionalrights("Task", "TaskEntry");
        //                    StrAction = "Update";
        //                    Btnsubmit.Text = "&Update";
        //                    DisplayHeaderTable(Convert.ToString(TaskEntryEdit[CurrentRow, 2]),"");
        //                    DisplayDtTable(Convert.ToString(TaskEntryEdit[CurrentRow, 2]),"");
        //                    tbTaskEntry.SelectedTab = Add;
        //                    SW.SWFormButtonStatus(this, "Update");
        //                    TaskEntryEdit.Col = 1;
                            
        //                }
        //                else if (TaskEntryEdit.ColSel == 6)
        //                {
        //                    SW.SetFunctionalrights("Task", "TaskEntry");
        //                    if (MdlAuto.StrDelete == "0")
        //                    {
        //                        MessageBox.Show("Delete not allowed", CompanyName);
        //                        return;
        //                    }
        //                    //if (SW.ChkReverseData("This Internal Work Order", "T002_ToolFlowProcess", "InternalWoNo", Convert.ToString(TaskEntryEdit[CurrentRow, 2]), "", "", "Tool Flowprocess"))
        //                    //{
        //                    //    if (SW.ChkReverseData("This Internal Work Order", "Tbl_ToolPrdEntHd", "InternalWoNo", Convert.ToString(TaskEntryEdit[CurrentRow, 2]), "", "", "Tool Production Entry"))
        //                    //    {
        //                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
        //                            {
        //                                String StrDeleteErrorResult;
        //                                DataTable DeleteDtData = new DataTable();
        //                                DeleteDtData = BL.TaskEntrySelect("Delete", "");
        //                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
        //                                TaskEntryEdit.Col = 1;

        //                                if (StrDeleteErrorResult == "547")
        //                                {
        //                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
        //                                }
        //                                else if (StrDeleteErrorResult == "No Error")
        //                                {
        //                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //                                    SW.SWCntrlsClear(this);
        //                                    FillGrid();

        //                                }
        //                                else
        //                                {
        //                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
        //                                }
        //                            }
        //                    //    }
        //                    //}
        //                    TaskEntryEdit.Col = 1;
        //                }
        //            }
        //        }
        //    }
        //}

        private void TaskEntryEdit_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value) != "")
                {
                    if (TaskEntryEdit.CurrentCell.ColumnIndex == 3)
                    {
                        
                        StrAction = "Update";
                        Btnsubmit.Text = "&Update";
                        string Vou = Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value);
                        txtEntryNo.Text = Vou.ToString().Substring(0,5);
                        txtEntryDate.Text = Convert.ToDateTime(TaskEntryEdit.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd");
                        DisplayDtTable("SelectDt", Vou);
                        tbTaskEntry.SelectedTab = Add;
                        ChkRevisionNo.Checked = true;
                      
                    }
                    else if (TaskEntryEdit.CurrentCell.ColumnIndex == 4)
                    {
                       
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.TaskEntrySelect(Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        private void txtSTaskEntry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TaskEntry");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSTaskEntry_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(txtSTaskEntry, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSTaskEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TaskEntry");
                        FrmV.ShowDialog(this);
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSTaskEntry_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TaskEntry");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSTaskEntry_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (txtSTaskEntry.Text != "")
                {
                    con = SW.SwotConnection();
                    con.Open();
                    cmd = new SqlCommand("select b.EntryNo,a.EntryDate from Tbl_TaskEntryHd a,Tbl_TaskEntryDt b where a.EntryNo=b.EntryNo And a.EntryNo='" + txtSTaskEntry.Text + "'", con);
                    TheReader = cmd.ExecuteReader();
                    int row = 0;
                    if (TheReader.HasRows)
                    {
                        TaskEntryEdit.Rows.Clear();
                        while (TheReader.Read())
                        {
                            TaskEntryEdit.Rows.Add();
                            TaskEntryEdit.Rows[row].Cells[0].Value = TheReader["EntryNo"].ToString();
                            TaskEntryEdit.Rows[row].Cells[1].Value = Convert.ToDateTime(TheReader["EntryDate"].ToString()).ToString("dd/MM/yyyy");
                            row += 1;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "EntryNo":
                    SW.SWComSearch("TaskEntryCallSearch", "EntryNo", "EntryNo", "", "", "", "", "", "", "", "", "");
                    break;
                case "EmpCode":
                    SW.SWComSearch("TaskEntryCallSearch", "EmpCode", "EmpCode", "", "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EntryNo":
                    txtSTaskEntry.Text = FrmViewNew.listvar;
                    break;
                    

                case "EmpCode":
                    int RowCount = FlxTaskEntry.Rows.Count;
                    if ((FlxTaskEntry.Row + 1) == RowCount)
                    {
                        if (SW.SWFlexGridCheckReapted(FlxTaskEntry, FrmViewNew.listvar, 2))
                        {
                            RowCount = FlxTaskEntry.Rows.Count;
                            FlxTaskEntry[RowCount - 1, 2] = FrmViewNew.listvar;
                            FlxTaskEntry[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            FlxTaskEntry[RowCount - 1, 4] = FrmViewNew.ListSubVar1;
                            FlxTaskEntry[RowCount - 1, 5] = FrmViewNew.ListSubVar2;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Employee Code Already Exists", SW.strCompanyName);
                    }
                    break;

                   
                   
            }
        }

        private void FlxTaskEntry_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                //if (FlxTaskEntry.MouseRow > 0 && FlxTaskEntry.MouseCol > 0)
                //{

                    if (FlxTaskEntry.ColSel == 2)
                    {
                        Callsearch("EmpCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TaskEntry");
                        FrmV.Show(this);
                    }

                //}

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxTaskEntry_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int SelectedRow = FlxTaskEntry.Row;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(FlxTaskEntry, FlxTaskEntry.Cols.Count, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (FlxTaskEntry.ColSel == 2)
                    {
                        Callsearch("EmpCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "TaskEntry");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    string MatCode = Convert.ToString(FlxTaskEntry[SelectedRow, 1]);
                    SW.C1RowDelete(FlxTaskEntry);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    if (Convert.ToString(FlxTaskEntry[SelectedRow, 1]) != "")
                    {
                        SW.C1RowInsert(FlxTaskEntry);
                    }
                }
                SW.SWRowHeaderNocomp(FlxTaskEntry);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRevisionNo_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRevisionNo.Checked == true)
            {
                LblRevisionNo.Visible = true;
                LblRevDate.Visible = true;
                txtRevNo.Visible = true;
                txtRevDate.Visible = true;
                dateTimePicker1.Visible = true;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                string com = txtEntryNo.Text + '/' + txtAccountYear.Text;
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(int,RevNo)) as 'RevNo' from Tbl_TaskEntryRevHd where EntryNo='" + com + "'", con);
                SDA.Fill(DS, "Tbl_TaskEntryRevHd");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DS.Tables[0].Rows[i]["RevNo"].ToString());
                        count += 1;
                    }
                }
                txtRevNo.Text = count.ToString();
                con.Close();
                txtRevDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            }
            else
            {
                LblRevisionNo.Visible = false;
                LblRevDate.Visible = false;
                txtRevNo.Visible = false;
                txtRevDate.Visible = false;
                dateTimePicker1.Visible = false;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                string com = txtEntryNo.Text + '/' + txtAccountYear.Text;
                SqlDataAdapter SDA = new SqlDataAdapter("select max(RevNo) as 'RevNo' from Tbl_TaskEntryRevHd where EntryNo='" + com + "'", con);
                SDA.Fill(DS, "Tbl_TaskEntryRevHd");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["RevNo"] != DBNull.Value)
                    {
                        txtRevNo.Text = DS.Tables[0].Rows[i]["RevNo"].ToString();
                    }
                    else
                    {
                        txtRevNo.Text = "";
                    }
                }
                txtRevNo.Text = "";
                txtRevDate.Text = "";
                con.Close();
            }
        }

        private void TaskEntryEdit_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value) != "")
                {
                    if (TaskEntryEdit.CurrentCell.ColumnIndex == 3)
                    {

                        StrAction = "Update";
                        Btnsubmit.Text = "&Update";
                        string Vou = Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value);
                        txtEntryNo.Text = Vou.ToString().Substring(0, 5);
                        txtEntryDate.Text = Convert.ToDateTime(TaskEntryEdit.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable("SelectHd");
                        DisplayDtTable("SelectDt", Vou);
                        tbTaskEntry.SelectedTab = Add;
                        ChkRevisionNo.Checked = true;

                    }
                    else if (TaskEntryEdit.CurrentCell.ColumnIndex == 4)
                    {

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.TaskEntrySelect(Convert.ToString(TaskEntryEdit.CurrentRow.Cells[0].Value), "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                //MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
                            FillGrid();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                TheReader.Close();
                con.Close();
            }
        }

       










    }
}
