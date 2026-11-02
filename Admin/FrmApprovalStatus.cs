using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.IO;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;
using SWOT_MFG;
namespace SWOT_MFG
{
    public partial class FrmApprovalStatus : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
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

        public FrmApprovalStatus()
        {
            InitializeComponent();
        }

        private void FrmApprovalStatus_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdApproval);
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (MdlAuto.UserProfileActivated == 1)
            {
                txtEmpCode.Text = MdlAuto.StrLoginEmployeeCode;//this is used while we login through the username 
                txtDepartmentName.Visible = false;
                txtEmployee.Visible = false;
                LblDep.Visible = false;
                LblEmployee.Visible = false;
                CmbStatus.Visible = false;
                LblStatusType.Visible = false;
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    this.Cursor = Cursors.WaitCursor;
                    LoadReport();
                    this.Cursor = Cursors.Default;
                }
                else
                {
                    MessageBox.Show("Request Type Should not Empty");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }


        public void LoadReport()
        {
            try
            {
                if (CmbType.Text == "Leave Request")
                {
                    GrdApproval.Cols = 11;
                }
                else
                {
                    GrdApproval.Cols = 12;
                }
                GrdApproval.Rows = 1;
                DataTable dt = new DataTable();
                double TotalReq=0;
                double Acc=0;
                double Rej = 0;
                double Pend = 0;
                DataTable DtEmp1 = new DataTable();

                dt = BL.ApprovalStatus("Process", CmbType.Text, txtEmpCode.Text, txtDepartmentName.Text, TxtRequestNo.Text, CmbStatus.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"));
                if (MdlAuto.UserProfileActivated == 1)
                {

                    var Results = from row in DtEmp1.AsEnumerable()
                                  where ((row.Field<string>("EmployeeCode") == MdlAuto.StrLoginEmployeeCode))
                                  select row;
                    DataTable Found = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                    }
                    DtEmp1 = dt;
                }

                if (dt.Rows.Count > 0)
                {
                    GrdApproval.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdApproval.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdApproval.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    //set merging, dragging and freezing permissions
                    GrdApproval.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdApproval.AllowDragging = AllowDraggingEnum.Both;
                    GrdApproval.AllowFreezing = AllowFreezingEnum.Both;

                    GrdApproval[0, 0] = "SI No";
                    GrdApproval[0, 1] = "Request Type";
                    GrdApproval[0, 2] = "Request No";
                    GrdApproval[0, 3] = "Request Date";
                    GrdApproval[0, 4] = "Department Name";
                    GrdApproval[0, 5] = "Employee Code";
                    GrdApproval[0, 6] = "Employee Name";
                    if (CmbType.Text == "Leave Request")
                    {
                        GrdApproval[0, 7] = "From Date";
                        GrdApproval[0, 8] = "To Date";
                        GrdApproval[0, 9] = "No of Days";
                        GrdApproval[0, 10] = "Approval Status";
                       
                    }
                    else if (CmbType.Text == "OD Request")
                    {
                        GrdApproval[0, 7] = "From Date";
                        GrdApproval[0, 8] = "To Date";
                        GrdApproval[0, 9] = "No of Days";
                        GrdApproval[0, 10] = "Type";
                        GrdApproval[0, 11] = "Approval Status";
                    }
                    else if (CmbType.Text == "Permission")
                    {
                        GrdApproval[0, 7] = "From Hrs";
                        GrdApproval[0, 8] = "To Hrs";
                        GrdApproval[0, 9] = "Total Hrs";
                        GrdApproval[0, 10] = "Type";
                        GrdApproval[0, 11] = "Approval Status";
                    }
                   



                    //GrdApproval[0, 7] = "First Level Approval";
                    //GrdApproval[0, 8] = "Second Level Approval";
                    //GrdApproval[0, 9] = "Third Level Approval";
                    //GrdApproval[0, 10] = "Approval Status";



                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdApproval.Rows = GrdApproval.Rows + 1;

                        GrdApproval[GrdApproval.Rows - 1, 0] = i + 1;
                        GrdApproval[GrdApproval.Rows - 1, 1] = dt.Rows[i]["RequestType"].ToString();
                        GrdApproval[GrdApproval.Rows - 1, 2] = dt.Rows[i]["RequestNo"].ToString();
                        GrdApproval[GrdApproval.Rows - 1, 3] = Convert.ToDateTime(dt.Rows[i]["RequestDate"]).ToString("dd/MM/yyyy");
                        GrdApproval[GrdApproval.Rows - 1, 4] = dt.Rows[i]["DepartmentName"].ToString();
                        GrdApproval[GrdApproval.Rows - 1, 5] = dt.Rows[i]["EmployeeCode"].ToString();
                        GrdApproval[GrdApproval.Rows - 1, 6] = dt.Rows[i]["EmployeeName"].ToString();
                        if (CmbType.Text == "Leave Request")
                        {
                            GrdApproval[GrdApproval.Rows - 1, 7] = dt.Rows[i]["FromT"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 8] = dt.Rows[i]["ToT"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 9] = dt.Rows[i]["TotalT"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 10] = dt.Rows[i]["Status"].ToString();
                           // GrdApproval[GrdApproval.Rows - 1, 10] = dt.Rows[i]["Permissiontype"].ToString();
                        }
                        else
                        {
                            GrdApproval[GrdApproval.Rows - 1, 7] = dt.Rows[i]["FromT"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 8] = dt.Rows[i]["ToT"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 9] = dt.Rows[i]["TotalT"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 10] = dt.Rows[i]["Permissiontype"].ToString();
                            GrdApproval[GrdApproval.Rows - 1, 11] = dt.Rows[i]["Status"].ToString();
                        }
                        //string Stage = dt.Rows[i]["stage"].ToString();
                        //if (Stage == "FirstLevelApproval")
                        //{
                        //    if (dt.Rows[i]["FirstApprovalFlag"].ToString() == "1" && dt.Rows[i]["Status"].ToString() == "Approved")
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 7] = "Approved";
                               
                        //    }
                        //    else if (dt.Rows[i]["FirstApprovalFlag"].ToString() == "1" && dt.Rows[i]["Status"].ToString() == "Rejected")
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 7] = "Rejected";
                        //    }
                        //    else
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 7] = "Pending";
                        //    }
                        //    GrdApproval[GrdApproval.Rows - 1, 8] = "Nil";
                        //    GrdApproval[GrdApproval.Rows - 1, 9] = "Nil";
                            
                        //}
                        //else if (Stage == "ScondLevelApproval")
                        //{
                        //    GrdApproval[GrdApproval.Rows - 1, 7] = "Approved";
                        //    if (dt.Rows[i]["SecondApprovalFlag"].ToString() == "1" && dt.Rows[i]["Status"].ToString() == "Approved")
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 8] = "Approved";
                        //    }
                        //    else if (dt.Rows[i]["SecondApprovalFlag"].ToString() == "1" && dt.Rows[i]["Status"].ToString() == "Rejected")
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 8] = "Rejected";
                        //    }
                        //    else
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 8] = "Pending";
                        //    }

                        //    GrdApproval[GrdApproval.Rows - 1, 9] = "Nil";
                        //}
                        //else if (Stage == "ThirdLevelApproval")
                        //{
                        //    GrdApproval[GrdApproval.Rows - 1, 7] = "Approved";
                        //    GrdApproval[GrdApproval.Rows - 1, 8] = "Approved";
                        //    if (dt.Rows[i]["ThirdApprovalFlag"].ToString() == "1" && dt.Rows[i]["Status"].ToString() == "Approved")
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 9] = "Approved";
                        //    }
                        //    else if (dt.Rows[i]["ThirdApprovalFlag"].ToString() == "1" && dt.Rows[i]["Status"].ToString() == "Rejected")
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 9] = "Rejected";
                        //    }
                        //    else
                        //    {
                        //        GrdApproval[GrdApproval.Rows - 1, 9] = "Pending";
                        //    }
                        //}
                        //else if (Stage == "Not Assigned")
                        //{
                        //    GrdApproval[GrdApproval.Rows - 1, 7] = "Nil";
                        //    GrdApproval[GrdApproval.Rows - 1, 8] = "Nil";
                        //    GrdApproval[GrdApproval.Rows - 1, 9] = "Nil";
                        //}

                        if (CmbType.Text == "Leave Request")
                        {
                            var rng = GrdApproval.GetCellRange(GrdApproval.Rows - 1, 10);
                            // create a brand new style for this cell,
                            // initialize it from the original style
                            var newStyle = GrdApproval.Styles.Add(null);
                            if (dt.Rows[i]["Status"].ToString() == "Approved")
                            {
                                newStyle.ForeColor = System.Drawing.Color.Green;
                            }
                            else if (dt.Rows[i]["Status"].ToString() == "Pending")
                            {
                                newStyle.ForeColor = System.Drawing.Color.DarkOrange;
                            }
                            else if (dt.Rows[i]["Status"].ToString() == "Rejected")
                            {
                                newStyle.ForeColor = System.Drawing.Color.Red;
                            }
                            // assign the new style to the cell
                            rng.Style = newStyle;
                        }
                        else
                        {
                            var rng = GrdApproval.GetCellRange(GrdApproval.Rows - 1, 11);
                            // create a brand new style for this cell,
                            // initialize it from the original style
                            var newStyle = GrdApproval.Styles.Add(null);
                            if (dt.Rows[i]["Status"].ToString() == "Approved")
                            {
                                newStyle.ForeColor = System.Drawing.Color.Green;
                            }
                            else if (dt.Rows[i]["Status"].ToString() == "Pending")
                            {
                                newStyle.ForeColor = System.Drawing.Color.DarkOrange;
                            }
                            else if (dt.Rows[i]["Status"].ToString() == "Rejected")
                            {
                                newStyle.ForeColor = System.Drawing.Color.Red;
                            }
                            // assign the new style to the cell
                            rng.Style = newStyle;
                        }
                        GrdApproval.AutoSizeCols();
                     

                    }

                   
                    if (dt.Rows.Count > 0)
                    {
                        var Approved = from row in dt.AsEnumerable()
                                       where ((row.Field<string>("Status") =="Approved"))
                                       select row;
                        var Pending = from row in dt.AsEnumerable()
                                       where ((row.Field<string>("Status") == "Pending"))
                                       select row;

                        var Rejected = from row in dt.AsEnumerable()
                                      where ((row.Field<string>("Status") == "Rejected"))
                                      select row;
                        DataTable ApprovedFound = new DataTable();
                        DataTable PendingFound = new DataTable();
                        DataTable RejectedFound = new DataTable();
                        ApprovedFound.Rows.Clear();
                        PendingFound.Rows.Clear();
                        RejectedFound.Rows.Clear();
                        if (Approved.Any())
                        {
                            ApprovedFound = Approved.CopyToDataTable();
                            Acc = ApprovedFound.Rows.Count;
                        }

                        if (Pending.Any())
                        {
                            PendingFound = Pending.CopyToDataTable();
                            Pend = PendingFound.Rows.Count;
                        }
                        if (Rejected.Any())
                        {
                            RejectedFound = Rejected.CopyToDataTable();
                            Rej = RejectedFound.Rows.Count;
                        }
                        TotalReq = dt.Rows.Count;



                    }
                


                }

                TxtTotalReq.Text = Convert.ToString(TotalReq);
                TxtApp.Text = Convert.ToString(Acc);
                TxtRej.Text = Convert.ToString(Rej);
                TxtPend.Text = Convert.ToString(Pend);

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            GrdApproval.Cols = 7;
            GrdApproval.Rows = 1;
            TxtRequestNo.Text = "";
            txtDepartmentName.Text = "";
            txtEmployee.Text = "";
            CmbType.SelectedIndex = -1;
            txtEmpCode.Text = "";
            txtDepCode.Text = "";
            CmbStatus.SelectedIndex = -1;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");




        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdApproval.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmApprovalStatus_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (e.CloseReason == CloseReason.UserClosing)
            {
                DialogResult result = MessageBox.Show("Do you want to exit?", "Dialog Title", MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    this.Hide();
                }
                else
                {
                    e.Cancel = true;
                }
            }
            else
            {
                e.Cancel = true;
            }
        }

        private void FrmApprovalStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                SW.EscapeEvent(this, e);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdApproval_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdApproval);
        }

        private void TxtReqType_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtReqType_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtReqType_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void txtDepartmentName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Department");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StatusApproval");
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

        private void txtDepartmentName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StatusApproval");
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

        private void txtDepartmentName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StatusApproval");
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

        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "ReqNo":
                    
                    SW.SWComSearch("[StatusApprovalCallsearch]", "RequestNo", "ReqNo", CmbType.Text, txtEmpCode.Text, txtDepCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), "", "", "", "");
                    break;
                case "Department":
                    SW.SWComSearch("[StatusApprovalCallsearch]", "DepName", "Department", CmbType.Text, TxtRequestNo.Text, txtEmpCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), "", "", "","");
                    break;
                case "EmpName":
                    SW.SWComSearch("[StatusApprovalCallsearch]", "Employee", "EmpName", CmbType.Text, TxtRequestNo.Text,txtDepCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), "", "", "","");
                    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "ReqNo":
                    TxtRequestNo.Text = FrmViewNew.listvar;
                    break;
                case "Department":
                    txtDepCode.Text = FrmViewNew.listvar;
                    txtDepartmentName.Text = FrmViewNew.ListSubVar;
                    break;
                case "EmpName":
                    txtEmpCode.Text = FrmViewNew.listvar;
                    txtEmployee.Text = FrmViewNew.ListSubVar;
                    break;
            
            
            
            
            
            }
        }

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (Dtp1.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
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

        private void Dtp1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "";
                            TxtFrom.Focus();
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
        }

        private void Dtp2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(Dtp2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Dtp2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
                            TxtTo.Focus();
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
        }

        private void TxtRequestNo_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("ReqNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StatusApproval");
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

        private void TxtRequestNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ReqNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StatusApproval");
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

        private void TxtRequestNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReqNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StatusApproval");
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

        private void TxtRequestNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtEmployee_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EmpName");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StatusApproval");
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

        private void txtEmployee_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EmpName");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "StatusApproval");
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

        private void txtEmployee_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EmpName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StatusApproval");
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

        private void CmbType_SelectedValueChanged(object sender, EventArgs e)
        {
            if(CmbType.Text =="Leave Request")
            {

                TxtRequestNo.Text = "";
                txtDepartmentName.Text = "";
                txtEmployee.Text = "";

            }
            else if (CmbType.Text == "Loan Request")
            {

                TxtRequestNo.Text = "";
                txtDepartmentName.Text = "";
                txtEmployee.Text = "";
            }
            else if (CmbType.Text == "Permission")
            {

                TxtRequestNo.Text = "";
                txtDepartmentName.Text = "";
                txtEmployee.Text = "";
            }
            else if (CmbType.Text == "Resignation")
            {

                TxtRequestNo.Text = "";
                txtDepartmentName.Text = "";
                txtEmployee.Text = "";
            }
        }

    }
}
