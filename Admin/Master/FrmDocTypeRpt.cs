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

namespace SWOT_MFG
{
    public partial class FrmDocTypeRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, Approveditem, ApproveditemUser;
        private int Approved = 8;
        private int Reject = 9;
        public FrmDocTypeRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void Fill()
        {

            FlexGridSupSch.Rows.Count = 1;
            DataSet DS = new DataSet();
            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
            DS = BL.SelectDOC(s);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexGridSupSch.Rows.Add();
                    FlexGridSupSch[i + 1, 1] = DS.Tables[0].Rows[i]["DocType"].ToString();
                    FlexGridSupSch[i + 1, 2] = DS.Tables[0].Rows[i]["docNo"].ToString();
                    FlexGridSupSch[i + 1, 3] = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                    FlexGridSupSch[i + 1, 4] = DS.Tables[0].Rows[i]["docValue"].ToString();
                    FlexGridSupSch[i + 1, 5] =Convert.ToDateTime(DS.Tables[0].Rows[i]["reqDateTime"]).ToString("dd/MM/yyyy");
                    FlexGridSupSch[i + 1, 6] = DS.Tables[0].Rows[i]["USerName"].ToString();
                    FlexGridSupSch[i + 1, 11] = DS.Tables[0].Rows[i]["ID"].ToString();
                    FlexGridSupSch[i + 1, 12] = DS.Tables[0].Rows[i]["C011_ID"].ToString();
                    FlexGridSupSch[i + 1, 7] = DS.Tables[0].Rows[i]["EmployeeName"].ToString();
                    FlexGridSupSch[i + 1, 8] = DS.Tables[0].Rows[i]["DepartmentName"].ToString();

                }
                FlexGridSupSch.AutoSizeCols();
                SW.SWRowHeaderNocomp(FlexGridSupSch);
            }

        }
        public void ChangeRecord(String StrAction)
        {

            String StrFlagtype = "";
            if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }

        }
        private void FrmDocTypeRpt_Load(object sender, EventArgs e)
        {
            Fill();
            Column checkboxCol = FlexGridSupSch.Cols[Approved];
            checkboxCol.DataType = typeof(Boolean);
            checkboxCol.Width = 75;

            Column checkboxCol1 = FlexGridSupSch.Cols[Reject];
            checkboxCol1.DataType = typeof(Boolean);
            checkboxCol1.Width = 75;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Update";


                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);

                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void InsertTable(string FlagType)
        {

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("docType", typeof(String)));
            DtData.Columns.Add(new DataColumn("docNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("docValue", typeof(String)));
            DtData.Columns.Add(new DataColumn("reqDateTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("isApproved", typeof(String)));
            DtData.Columns.Add(new DataColumn("apprDateTime", typeof(String)));
            DtData.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(String)));
            DtData.Columns.Add(new DataColumn("CC", typeof(String)));
            DtData.Columns.Add(new DataColumn("ID", typeof(int)));
            DtData.Columns.Add(new DataColumn("C011_ID", typeof(String)));

            for (int i = 1; i < FlexGridSupSch.Rows.Count; i++)
            {
                if (Convert.ToBoolean(FlexGridSupSch[i, 8]) == true || Convert.ToBoolean(FlexGridSupSch[i, 9]) == true)
                {
                    String Approved = Convert.ToString(FlexGridSupSch[i, 8]);
                    String ChkApproved;
                    if (Approved == "True")
                    {
                        ChkApproved = "Y";
                    }
                    else
                    {
                        ChkApproved = "N";
                    }
                    String Approved1 = Convert.ToString(FlexGridSupSch[i, 9]);
                    String ChkApproved1;
                    if (Approved1 == "True")
                    {
                        ChkApproved1 = "Y";
                    }
                    else
                    {
                        ChkApproved1 = "N";
                    }

                    DRow = DtData.NewRow();
                    DRow["docType"] = Convert.ToString(FlexGridSupSch[i, 1]);
                    DRow["docNo"] = Convert.ToString(FlexGridSupSch[i, 2]);
                    DRow["docValue"] = Convert.ToString(FlexGridSupSch[i, 4]);
                    DRow["reqDateTime"] = Convert.ToString(FlexGridSupSch[i, 5]);
                    DRow["remarks"] = Convert.ToString(FlexGridSupSch[i, 6]);
                    DRow["isApproved"] = ChkApproved;
                    DRow["markAsNextLevelApproval"] = ChkApproved1;
                    DRow["CC"] = Convert.ToString(FlexGridSupSch[i, 10]);
                    DRow["ID"] = Convert.ToInt32(FlexGridSupSch[i, 11]);
                    DRow["C011_ID"] = Convert.ToString(FlexGridSupSch[i, 12]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }
            }

            DtInsert = BL.DocApproval(DtAllocate, FlagType, MdlAuto.StrLoginEmployeeCode);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                Fill();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FlexGridSupSch_Click(object sender, EventArgs e)
        {
            if (FlexGridSupSch.ColSel != 8 && FlexGridSupSch.ColSel != 13)
            {
                //if (FlexGridSupSch.RowSel >= 0)
                //{
                int selectedRow = FlexGridSupSch.Row;
                string Type = Convert.ToString(FlexGridSupSch[selectedRow, 12]);
                if (Type == "1101")
                {

                    String IndentNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmPurIndent PurIndent = new FrmPurIndent(IndentNo);
                    PurIndent.Dock = DockStyle.None;
                    PurIndent.Location = new Point(1, 0);
                    PurIndent.StartPosition = FormStartPosition.CenterScreen;
                    PurIndent.Show();
                    PurIndent.call();
                    PurIndent.BringToFront();
                    //this.Close();

                }
                //if (Type == "1116")
                //{

                //    String DocNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                //    this.Close();
                //    FrmApprovalRequest AppReq = new FrmApprovalRequest(DocNo);
                //    AppReq.Dock = DockStyle.None;
                //    AppReq.Location = new Point(1, 0);
                //    AppReq.StartPosition = FormStartPosition.CenterParent;
                //    AppReq.Show();
                //    AppReq.call();
                //    AppReq.BringToFront();
                //    //this.Close();

                //}
                //else if (Type == "1111")
                //{

                //    String EntryNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                //    this.Close();
                //    FrmCaliEntry CE = new FrmCaliEntry(EntryNo);
                //    CE.Dock = DockStyle.None;
                //    CE.Location = new Point(1, 0);
                //    CE.StartPosition = FormStartPosition.CenterParent;
                //    CE.Show();
                //    CE.call();
                //    CE.BringToFront();
                //    //this.Close();

                //}
                else if (Type == "1103")
                {

                    String AmndNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String PoDate = SW.SWGet_Name("PoAmdDate", "Tbl_POSupplierAmdHd", "PoAmdNo", AmndNo);
                    String PoGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                    {
                        FrmSuppPOAmdGST SuppPoAmdGST = new FrmSuppPOAmdGST(AmndNo);
                        SuppPoAmdGST.Dock = DockStyle.None;
                        SuppPoAmdGST.Location = new Point(1, 0);
                        SuppPoAmdGST.StartPosition = FormStartPosition.CenterScreen;
                        SuppPoAmdGST.Show();
                        SuppPoAmdGST.call();
                        SuppPoAmdGST.BringToFront();
                    }
                    else
                    {
                        FrmSuppPOAmd SuppPoAmd = new FrmSuppPOAmd(AmndNo);
                        SuppPoAmd.Dock = DockStyle.None;
                        SuppPoAmd.Location = new Point(1, 0);
                        SuppPoAmd.StartPosition = FormStartPosition.CenterScreen;
                        SuppPoAmd.Show();
                        SuppPoAmd.call();
                        SuppPoAmd.BringToFront();
                    }
                    this.Close();

                }
                else if (Type == "1102")
                {

                    String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String PoDate = SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", PoNo);
                    String PoGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                    {
                        FrmPOSupplierGST POSupplierGST = new FrmPOSupplierGST(PoNo);
                        POSupplierGST.Dock = DockStyle.None;
                        POSupplierGST.Location = new Point(1, 0);
                        POSupplierGST.StartPosition = FormStartPosition.CenterScreen;
                        POSupplierGST.Show();
                        POSupplierGST.call();
                        POSupplierGST.BringToFront();
                    }
                    else
                    {
                        FrmPOSupplier POSupplier = new FrmPOSupplier(PoNo);
                        POSupplier.Dock = DockStyle.None;
                        POSupplier.Location = new Point(1, 0);
                        POSupplier.StartPosition = FormStartPosition.CenterScreen;
                        POSupplier.Show();
                        POSupplier.call();
                        POSupplier.BringToFront();
                    }
                    this.Close();
                }
                else if (Type == "1104")
                {

                    String PONo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String PoDate = SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PoNo", PONo);
                    String PoGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                    {
                        FrmSCPOGST SCPOGST = new FrmSCPOGST(PONo);
                        SCPOGST.Dock = DockStyle.None;
                        SCPOGST.Location = new Point(1, 0);
                        SCPOGST.StartPosition = FormStartPosition.CenterScreen;
                        SCPOGST.Show();
                        SCPOGST.call();
                        SCPOGST.BringToFront();
                    }
                    else
                    {
                        FrmSCPO SCPO = new FrmSCPO(PONo);
                        SCPO.Dock = DockStyle.None;
                        SCPO.Location = new Point(1, 0);
                        SCPO.StartPosition = FormStartPosition.CenterScreen;
                        SCPO.Show();
                        SCPO.call();
                        SCPO.BringToFront();
                    }
                    this.Close();

                }
                else if (Type == "1105")
                {

                    String SCPOAmd = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String PoDate = SW.SWGet_Name("SubConPoAmdDate", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", SCPOAmd);
                    String PoGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                    {
                        FrmSCPOAmdGST SCPOAmdendGST = new FrmSCPOAmdGST(SCPOAmd);
                        SCPOAmdendGST.Dock = DockStyle.None;
                        SCPOAmdendGST.Location = new Point(1, 0);
                        SCPOAmdendGST.StartPosition = FormStartPosition.CenterScreen;
                        SCPOAmdendGST.Show();
                        SCPOAmdendGST.call();
                        SCPOAmdendGST.BringToFront();
                    }
                    else
                    {
                        FrmSCPOAmd SCPOAmdend = new FrmSCPOAmd(SCPOAmd);
                        SCPOAmdend.Dock = DockStyle.None;
                        SCPOAmdend.Location = new Point(1, 0);
                        SCPOAmdend.StartPosition = FormStartPosition.CenterScreen;
                        SCPOAmdend.Show();
                        SCPOAmdend.call();
                        SCPOAmdend.BringToFront();
                    }
                    this.Close();

                }
                else if (Type == "1106")
                {

                    String WoNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String PoDate = SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", WoNo);
                    String PoGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                    {
                        WorkOrderGST OrderGST = new WorkOrderGST(WoNo);
                        OrderGST.Dock = DockStyle.None;
                        OrderGST.Location = new Point(1, 0);
                        OrderGST.StartPosition = FormStartPosition.CenterScreen;
                        OrderGST.Show();
                        OrderGST.call();
                        OrderGST.BringToFront();
                    }
                    else
                    {
                        WorkOrder Order = new WorkOrder(WoNo);
                        Order.Dock = DockStyle.None;
                        Order.Location = new Point(1, 0);
                        Order.StartPosition = FormStartPosition.CenterScreen;
                        Order.Show();
                        Order.call();
                        Order.BringToFront();
                    }

                    this.Close();

                }
                else if (Type == "1107")
                {

                    String AmndNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String PoDate = SW.SWGet_Name("AmendmentDate", "Tbl_WoAmdHd", "WoAmendmentNo", AmndNo);
                    String PoGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                    {
                        WorkOrderAmendMentGST AmendMentGST = new WorkOrderAmendMentGST(AmndNo);
                        AmendMentGST.Dock = DockStyle.None;
                        AmendMentGST.Location = new Point(1, 0);
                        AmendMentGST.StartPosition = FormStartPosition.CenterScreen;
                        AmendMentGST.Show();
                        AmendMentGST.call();
                        AmendMentGST.BringToFront();
                    }
                    else
                    {
                        WorkOrderAmendMent AmendMent = new WorkOrderAmendMent(AmndNo);
                        AmendMent.Dock = DockStyle.None;
                        AmendMent.Location = new Point(1, 0);
                        AmendMent.StartPosition = FormStartPosition.CenterScreen;
                        AmendMent.Show();
                        AmendMent.call();
                        AmendMent.BringToFront();
                    }
                    this.Close();

                }
                else if (Type == "1116")
                {

                    String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmSupSch MonthSch = new FrmSupSch(MonthSchNo);
                    MonthSch.Dock = DockStyle.None;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    MonthSch.Show();
                    MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1117")
                {

                    String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmSupSchPOAmd MonthSch = new FrmSupSchPOAmd(MonthSchNo);
                    MonthSch.Dock = DockStyle.None;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    MonthSch.Show();
                    MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1118")
                {

                    String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmSupSch MonthSch = new FrmSupSch(MonthSchNo);
                    MonthSch.Dock = DockStyle.None;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    MonthSch.Show();
                    MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1119")
                {

                    String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmSubConPoSchAmd MonthSch = new FrmSubConPoSchAmd(MonthSchNo);
                    MonthSch.Dock = DockStyle.None;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    MonthSch.Show();
                    MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1120")
                {

                    String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmCustomerQuot MonthSch = new FrmCustomerQuot(MonthSchNo);
                    MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                    MonthSch.Show(FrmCustomerQuot.ActiveForm);
                    MonthSch.call();
                    //MonthSch.Dock = DockStyle.None;
                    //MonthSch.Location = new Point(1, 0);
                    //MonthSch.StartPosition = FormStartPosition.CenterParent;
                    //MonthSch.Show();
                    //MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1121")
                {

                    String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmLeaveRequestApproval MonthSch = new FrmLeaveRequestApproval(LeaverequestNo);
                    MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                    MonthSch.Show(FrmLeaveRequestApproval.ActiveForm);
                    //MonthSch.BringToFront();
                    //MonthSch.Dock = DockStyle.None;
                    //MonthSch.Location = new Point(1, 0);
                    //MonthSch.StartPosition = FormStartPosition.CenterParent;
                    //MonthSch.Show();
                    //MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1122")
                {

                    String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmPermissionApproval MonthSch = new FrmPermissionApproval(LeaverequestNo);
                    MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                    MonthSch.Show(FrmPermissionApproval.ActiveForm);
                    //MonthSch.BringToFront();
                    //MonthSch.Dock = DockStyle.None;
                    //MonthSch.Location = new Point(1, 0);
                    //MonthSch.StartPosition = FormStartPosition.CenterParent;
                    //MonthSch.Show();
                    //MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1123")
                {

                    String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmODRequestEmpApproval MonthSch = new FrmODRequestEmpApproval(LeaverequestNo);
                    MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                    MonthSch.Show(FrmPermissionApproval.ActiveForm);
                    //MonthSch.BringToFront();
                    //MonthSch.Dock = DockStyle.None;
                    //MonthSch.Location = new Point(1, 0);
                    //MonthSch.StartPosition = FormStartPosition.CenterParent;
                    //MonthSch.Show();
                    //MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1124")
                {

                    String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    FrmLoanApproval MonthSch = new FrmLoanApproval(LeaverequestNo);
                    MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterParent;
                    //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                    MonthSch.Show(FrmPermissionApproval.ActiveForm);
                    //MonthSch.BringToFront();
                    //MonthSch.Dock = DockStyle.None;
                    //MonthSch.Location = new Point(1, 0);
                    //MonthSch.StartPosition = FormStartPosition.CenterParent;
                    //MonthSch.Show();
                    //MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1108")
                {

                    String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    MonthlySchedule MonthSch = new MonthlySchedule(MonthSchNo);
                    MonthSch.Dock = DockStyle.None;
                    MonthSch.Location = new Point(1, 0);
                    MonthSch.StartPosition = FormStartPosition.CenterScreen;
                    MonthSch.Show();
                    MonthSch.call();
                    MonthSch.BringToFront();
                    this.Close();

                }
                else if (Type == "1109")
                {

                    String SchAmendmentNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    ScheduleAmendment SchAmend = new ScheduleAmendment(SchAmendmentNo);
                    SchAmend.Dock = DockStyle.None;
                    SchAmend.Location = new Point(1, 0);
                    SchAmend.StartPosition = FormStartPosition.CenterScreen;
                    SchAmend.Show();
                    SchAmend.call();
                    SchAmend.BringToFront();
                    this.Close();

                }
                else if (Type == "1110")
                {

                    String RetDC = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    this.Close();
                    frmRetDc DC = new frmRetDc(RetDC);
                    DC.Dock = DockStyle.None;
                    DC.Location = new Point(1, 0);
                    DC.StartPosition = FormStartPosition.CenterScreen;
                    DC.Show();
                    DC.call();
                    DC.BringToFront();
                    this.Close();
                }
                else if (Type == "1112")
                {

                    String ServiceNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    String ServiceDate = SW.SWGet_Name("ServicePoDate", "Tbl_ServicePOHd", "ServicePoNo", ServiceNo);
                    String ServiceGSTDate = "01/07/2017 0:00:00";
                    this.Close();
                    if (Convert.ToDateTime(ServiceDate) >= Convert.ToDateTime(ServiceGSTDate))
                    {
                        FrmServicePoGST ServicePoGst = new FrmServicePoGST(ServiceNo);
                        ServicePoGst.Dock = DockStyle.None;
                        ServicePoGst.Location = new Point(1, 0);
                        ServicePoGst.StartPosition = FormStartPosition.CenterScreen;
                        ServicePoGst.Show();
                        ServicePoGst.call();
                        ServicePoGst.BringToFront();

                    }
                    else
                    {
                        FrmServicePo ServicePo = new FrmServicePo(ServiceNo);
                        ServicePo.Dock = DockStyle.None;
                        ServicePo.Location = new Point(1, 0);
                        ServicePo.StartPosition = FormStartPosition.CenterScreen;
                        ServicePo.Show();
                        ServicePo.call();
                        ServicePo.BringToFront();

                    }
                    this.Close();

                }

                else if (Type == "1115")
                {

                    //String ServiceAmdNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                    //String ServiceAmdDate = SW.SWGet_Name("AmendServicePoDate", "Tbl_ServicePOAmdHd", "AmendServicePoNo", ServiceAmdNo);
                    //String ServiceGSTDate = "01/07/2017 0:00:00";
                    //this.Close();
                    //if (Convert.ToDateTime(ServiceAmdDate) >= Convert.ToDateTime(ServiceGSTDate))
                    //{
                    //    FrmServicePoAmendmentGST ServicePoAmendGst = new FrmServicePoAmendmentGST(ServiceAmdNo);
                    //    ServicePoAmendGst.Dock = DockStyle.None;
                    //    ServicePoAmendGst.Location = new Point(1, 0);
                    //    ServicePoAmendGst.StartPosition = FormStartPosition.CenterParent;
                    //    ServicePoAmendGst.Show();
                    //    ServicePoAmendGst.call();
                    //    ServicePoAmendGst.BringToFront();

                    //}
                    //this.Close();
                }
                //Fill();
            }
            else
            {
                if (FlexGridSupSch.ColSel != 1 && FlexGridSupSch.ColSel != 2 && FlexGridSupSch.ColSel != 3 && FlexGridSupSch.ColSel != 4
                    && FlexGridSupSch.ColSel != 5 && FlexGridSupSch.ColSel != 6 && FlexGridSupSch.ColSel != 7 && FlexGridSupSch.ColSel != 8 && FlexGridSupSch.ColSel != 9)
                {
                    if (FlexGridSupSch.ColSel == 13)
                    {
                        int selectedRow = FlexGridSupSch.Row;
                        String Docno = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                        String DocType = Convert.ToString(FlexGridSupSch[selectedRow, 1]);

                        string Type232 = Convert.ToString(FlexGridSupSch[selectedRow, 12]);
                        if (Type232 == "1101")    //Purchase indent 
                        {
                        }
                        else if (Type232 == "1102")   //Supplier PO   
                        {
                            //string TermsId = SW.SWGet_Name("TermsId", "Tbl_POSupplierTerms", "PoNo", Convert.ToString(com));
                            //if (TermsId != "" && TermsId != "0")
                            //{
                            //    FrmRptView frmrep1 = new FrmRptView("Reports//SuppPoTransTerms.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                            //    frmrep1.Show();
                            //}
                            //else
                            //{
                            FrmRptView frmrep = new FrmRptView("Reports//SuppPoTrans.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + Docno + "')", "Bt", "", "", 0, "");
                            frmrep.Show();
                            //}
                        }
                        else if (Type232 == "1103")   //Supplier PO Amend 
                        {
                            FrmRptView frmrep = new FrmRptView("Reports\\SuppPoAmend.rpt", ("({Tbl_POSupplierAmdHd.PoAmdNo} = '") + Docno + "')", "Bt", "", "", 0, "");
                            frmrep.Show();
                        }
                        else if (Type232 == "1104")     //SuppCond PO 
                        {
                            FrmRptView frmrep = new FrmRptView("Reports\\SubConPo.rpt", ("({Tbl_ScPoHd.PoNo} = '") + Docno + "')", "Bt", "", "", 0, "");
                            frmrep.Show();
                        }
                        else if (Type232 == "1105")      // SuppCond PO Amend   
                        {
                            FrmRptView frmrep = new FrmRptView("Reports\\SCPoAmend.rpt", ("({Tbl_SubConPoAmdHD.SubConPoAmdNo} = '") + Docno + "')", "Bt", "", "", 0, "");
                            frmrep.Show();
                        }
                        else if (Type232 == "1106")      // Work Order
                        {
                            string strFormula = "({Tbl_CustPo1Hd.WoNo} = '" + Docno.ToString() + "')";
                            FrmRptView frmrep1 = new FrmRptView("Reports\\CustomerWo.rpt", strFormula, "all", "", "", 0, "");
                            frmrep1.Show();
                        }
                        else if (Type232 == "1107")      // Work Order  Amend
                        {
                            string strFormula = "({Tbl_WoAmdHd.WoAmendmentNo} = '" + Docno.ToString() + "')";
                            FrmRptView frmrep1 = new FrmRptView("Reports\\CustomerWoAmd.rpt", strFormula, "all", "", "", 0, "");
                            frmrep1.Show();
                        }
                        else if (Type232 == "1120")      // Customer Quotation 
                        {
                            string strFormula = "({Tbl_QuotationHd.QuotationNo} = '" + Docno.ToString() + "')";
                            FrmRptView frmrep1 = new FrmRptView("Reports\\CustomerQuotation.rpt", strFormula, "all", "", "", 0, "");
                            frmrep1.Show();
                        }
                    }
                }
            }
        }

        private void FlexGridSupSch_CellChecked(object sender, RowColEventArgs e)
        {
            int current = FlexGridSupSch.Row;
            if (FlexGridSupSch.ColSel == 8)
            {
                if (Convert.ToBoolean(FlexGridSupSch[current, 8]) == true)
                {
                    FlexGridSupSch[current, 9] = false;
                }
            }

            if (FlexGridSupSch.ColSel == 9)
            {
                if (Convert.ToBoolean(FlexGridSupSch[current, 9]) == true)
                {
                    FlexGridSupSch[current, 8] = false;
                }
            }
        }

        private void FlexGridSupSch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (e.KeyCode.Equals(Keys.Enter))
                {
                    if (FlexGridSupSch.RowSel >= 0)
                    {
                        int selectedRow = FlexGridSupSch.Row;
                        string Type = Convert.ToString(FlexGridSupSch[selectedRow, 12]);
                        if (Type == "1101")
                        {

                            String IndentNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmPurIndent PurIndent = new FrmPurIndent(IndentNo);
                            PurIndent.Dock = DockStyle.None;
                            PurIndent.Location = new Point(1, 0);
                            PurIndent.StartPosition = FormStartPosition.CenterParent;
                            PurIndent.Show();
                            PurIndent.call();
                            PurIndent.BringToFront();
                            //this.Close();

                        }
                        //if (Type == "1116")
                        //{

                        //    String DocNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                        //    this.Close();
                        //    FrmApprovalRequest AppReq = new FrmApprovalRequest(DocNo);
                        //    AppReq.Dock = DockStyle.None;
                        //    AppReq.Location = new Point(1, 0);
                        //    AppReq.StartPosition = FormStartPosition.CenterParent;
                        //    AppReq.Show();
                        //    AppReq.call();
                        //    AppReq.BringToFront();
                        //    //this.Close();

                        //}
                        //else if (Type == "1111")
                        //{

                        //    String EntryNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                        //    this.Close();
                        //    FrmCaliEntry CE = new FrmCaliEntry(EntryNo);
                        //    CE.Dock = DockStyle.None;
                        //    CE.Location = new Point(1, 0);
                        //    CE.StartPosition = FormStartPosition.CenterParent;
                        //    CE.Show();
                        //    CE.call();
                        //    CE.BringToFront();
                        //    //this.Close();

                        //}
                        else if (Type == "1103")
                        {

                            String AmndNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String PoDate = SW.SWGet_Name("PoAmdDate", "Tbl_POSupplierAmdHd", "PoAmdNo", AmndNo);
                            String PoGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                            {
                                FrmSuppPOAmdGST SuppPoAmdGST = new FrmSuppPOAmdGST(AmndNo);
                                SuppPoAmdGST.Dock = DockStyle.None;
                                SuppPoAmdGST.Location = new Point(1, 0);
                                SuppPoAmdGST.StartPosition = FormStartPosition.CenterParent;
                                SuppPoAmdGST.Show();
                                SuppPoAmdGST.call();
                                SuppPoAmdGST.BringToFront();
                            }
                            else
                            {
                                FrmSuppPOAmd SuppPoAmd = new FrmSuppPOAmd(AmndNo);
                                SuppPoAmd.Dock = DockStyle.None;
                                SuppPoAmd.Location = new Point(1, 0);
                                SuppPoAmd.StartPosition = FormStartPosition.CenterParent;
                                SuppPoAmd.Show();
                                SuppPoAmd.call();
                                SuppPoAmd.BringToFront();
                            }
                            this.Close();

                        }
                        else if (Type == "1102")
                        {

                            String PoNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String PoDate = SW.SWGet_Name("PoDate", "Tbl_POSupplierHd", "PoNo", PoNo);
                            String PoGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                            {
                                FrmPOSupplierGST POSupplierGST = new FrmPOSupplierGST(PoNo);
                                POSupplierGST.Dock = DockStyle.None;
                                POSupplierGST.Location = new Point(1, 0);
                                POSupplierGST.StartPosition = FormStartPosition.CenterParent;
                                POSupplierGST.Show();
                                POSupplierGST.call();
                                POSupplierGST.BringToFront();
                            }
                            else
                            {
                                FrmPOSupplier POSupplier = new FrmPOSupplier(PoNo);
                                POSupplier.Dock = DockStyle.None;
                                POSupplier.Location = new Point(1, 0);
                                POSupplier.StartPosition = FormStartPosition.CenterParent;
                                POSupplier.Show();
                                POSupplier.call();
                                POSupplier.BringToFront();
                            }
                            this.Close();
                        }
                        else if (Type == "1104")
                        {

                            String PONo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String PoDate = SW.SWGet_Name("PODt", "Tbl_SCPOHd", "PoNo", PONo);
                            String PoGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                            {
                                FrmSCPOGST SCPOGST = new FrmSCPOGST(PONo);
                                SCPOGST.Dock = DockStyle.None;
                                SCPOGST.Location = new Point(1, 0);
                                SCPOGST.StartPosition = FormStartPosition.CenterParent;
                                SCPOGST.Show();
                                SCPOGST.call();
                                SCPOGST.BringToFront();
                            }
                            else
                            {
                                FrmSCPO SCPO = new FrmSCPO(PONo);
                                SCPO.Dock = DockStyle.None;
                                SCPO.Location = new Point(1, 0);
                                SCPO.StartPosition = FormStartPosition.CenterParent;
                                SCPO.Show();
                                SCPO.call();
                                SCPO.BringToFront();
                            }
                            this.Close();

                        }
                        else if (Type == "1105")
                        {

                            String SCPOAmd = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String PoDate = SW.SWGet_Name("SubConPoAmdDate", "Tbl_SubConPoAmdHD", "SubConPoAmdNo", SCPOAmd);
                            String PoGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                            {
                                FrmSCPOAmdGST SCPOAmdendGST = new FrmSCPOAmdGST(SCPOAmd);
                                SCPOAmdendGST.Dock = DockStyle.None;
                                SCPOAmdendGST.Location = new Point(1, 0);
                                SCPOAmdendGST.StartPosition = FormStartPosition.CenterParent;
                                SCPOAmdendGST.Show();
                                SCPOAmdendGST.call();
                                SCPOAmdendGST.BringToFront();
                            }
                            else
                            {
                                FrmSCPOAmd SCPOAmdend = new FrmSCPOAmd(SCPOAmd);
                                SCPOAmdend.Dock = DockStyle.None;
                                SCPOAmdend.Location = new Point(1, 0);
                                SCPOAmdend.StartPosition = FormStartPosition.CenterParent;
                                SCPOAmdend.Show();
                                SCPOAmdend.call();
                                SCPOAmdend.BringToFront();
                            }
                            this.Close();

                        }
                        else if (Type == "1106")
                        {

                            String WoNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String PoDate = SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", WoNo);
                            String PoGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                            {
                                WorkOrderGST OrderGST = new WorkOrderGST(WoNo);
                                OrderGST.Dock = DockStyle.None;
                                OrderGST.Location = new Point(1, 0);
                                OrderGST.StartPosition = FormStartPosition.CenterParent;
                                OrderGST.Show();
                                OrderGST.call();
                                OrderGST.BringToFront();
                            }
                            else
                            {
                                WorkOrder Order = new WorkOrder(WoNo);
                                Order.Dock = DockStyle.None;
                                Order.Location = new Point(1, 0);
                                Order.StartPosition = FormStartPosition.CenterParent;
                                Order.Show();
                                Order.call();
                                Order.BringToFront();
                            }

                            this.Close();

                        }
                        else if (Type == "1107")
                        {

                            String AmndNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String PoDate = SW.SWGet_Name("AmendmentDate", "Tbl_WoAmdHd", "WoAmendmentNo", AmndNo);
                            String PoGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(PoGSTDate))
                            {
                                WorkOrderAmendMentGST AmendMentGST = new WorkOrderAmendMentGST(AmndNo);
                                AmendMentGST.Dock = DockStyle.None;
                                AmendMentGST.Location = new Point(1, 0);
                                AmendMentGST.StartPosition = FormStartPosition.CenterParent;
                                AmendMentGST.Show();
                                AmendMentGST.call();
                                AmendMentGST.BringToFront();
                            }
                            else
                            {
                                WorkOrderAmendMent AmendMent = new WorkOrderAmendMent(AmndNo);
                                AmendMent.Dock = DockStyle.None;
                                AmendMent.Location = new Point(1, 0);
                                AmendMent.StartPosition = FormStartPosition.CenterParent;
                                AmendMent.Show();
                                AmendMent.call();
                                AmendMent.BringToFront();
                            }
                            this.Close();

                        }
                        else if (Type == "1116")
                        {

                            String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmSupSch MonthSch = new FrmSupSch(MonthSchNo);
                            MonthSch.Dock = DockStyle.None;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            MonthSch.Show();
                            MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1117")
                        {

                            String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmSupSchPOAmd MonthSch = new FrmSupSchPOAmd(MonthSchNo);
                            MonthSch.Dock = DockStyle.None;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            MonthSch.Show();
                            MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1118")
                        {

                            String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmSupSch MonthSch = new FrmSupSch(MonthSchNo);
                            MonthSch.Dock = DockStyle.None;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            MonthSch.Show();
                            MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1119")
                        {

                            String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmSubConPoSchAmd MonthSch = new FrmSubConPoSchAmd(MonthSchNo);
                            MonthSch.Dock = DockStyle.None;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            MonthSch.Show();
                            MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1120")
                        {

                            String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmCustomerQuot MonthSch = new FrmCustomerQuot(MonthSchNo);
                            MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                            MonthSch.Show(FrmCustomerQuot.ActiveForm);
                            MonthSch.call();
                            //MonthSch.Dock = DockStyle.None;
                            //MonthSch.Location = new Point(1, 0);
                            //MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Show();
                            //MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1121")
                        {

                            String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmLeaveRequestApproval MonthSch = new FrmLeaveRequestApproval(LeaverequestNo);
                            MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                            MonthSch.Show(FrmLeaveRequestApproval.ActiveForm);
                            //MonthSch.BringToFront();
                            //MonthSch.Dock = DockStyle.None;
                            //MonthSch.Location = new Point(1, 0);
                            //MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Show();
                            //MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1122")
                        {

                            String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmPermissionApproval MonthSch = new FrmPermissionApproval(LeaverequestNo);
                            MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                            MonthSch.Show(FrmPermissionApproval.ActiveForm);
                            //MonthSch.BringToFront();
                            //MonthSch.Dock = DockStyle.None;
                            //MonthSch.Location = new Point(1, 0);
                            //MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Show();
                            //MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1123")
                        {

                            String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmODRequestEmpApproval MonthSch = new FrmODRequestEmpApproval(LeaverequestNo);
                            MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                            MonthSch.Show(FrmPermissionApproval.ActiveForm);
                            //MonthSch.BringToFront();
                            //MonthSch.Dock = DockStyle.None;
                            //MonthSch.Location = new Point(1, 0);
                            //MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Show();
                            //MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1124")
                        {

                            String LeaverequestNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            FrmLoanApproval MonthSch = new FrmLoanApproval(LeaverequestNo);
                            MonthSch.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Location = new System.Drawing.Point((FrmCustomerQuot.ActiveForm.Location.X + FrmCustomerQuot.ActiveForm.Width / 2) - (MonthSch.Width / 2), (FrmCustomerQuot.ActiveForm.Location.Y + FrmCustomerQuot.ActiveForm.Height / 2) - (MonthSch.Height / 2));
                            MonthSch.Show(FrmPermissionApproval.ActiveForm);
                            //MonthSch.BringToFront();
                            //MonthSch.Dock = DockStyle.None;
                            //MonthSch.Location = new Point(1, 0);
                            //MonthSch.StartPosition = FormStartPosition.CenterParent;
                            //MonthSch.Show();
                            //MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1108")
                        {

                            String MonthSchNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            MonthlySchedule MonthSch = new MonthlySchedule(MonthSchNo);
                            MonthSch.Dock = DockStyle.None;
                            MonthSch.Location = new Point(1, 0);
                            MonthSch.StartPosition = FormStartPosition.CenterParent;
                            MonthSch.Show();
                            MonthSch.call();
                            MonthSch.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1109")
                        {

                            String SchAmendmentNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            ScheduleAmendment SchAmend = new ScheduleAmendment(SchAmendmentNo);
                            SchAmend.Dock = DockStyle.None;
                            SchAmend.Location = new Point(1, 0);
                            SchAmend.StartPosition = FormStartPosition.CenterParent;
                            SchAmend.Show();
                            SchAmend.call();
                            SchAmend.BringToFront();
                            this.Close();

                        }
                        else if (Type == "1110")
                        {

                            String RetDC = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            this.Close();
                            frmRetDc DC = new frmRetDc(RetDC);
                            DC.Dock = DockStyle.None;
                            DC.Location = new Point(1, 0);
                            DC.StartPosition = FormStartPosition.CenterParent;
                            DC.Show();
                            DC.call();
                            DC.BringToFront();
                            this.Close();
                        }
                        else if (Type == "1112")
                        {

                            String ServiceNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            String ServiceDate = SW.SWGet_Name("ServicePoDate", "Tbl_ServicePOHd", "ServicePoNo", ServiceNo);
                            String ServiceGSTDate = "01/07/2017 0:00:00";
                            this.Close();
                            if (Convert.ToDateTime(ServiceDate) >= Convert.ToDateTime(ServiceGSTDate))
                            {
                                FrmServicePoGST ServicePoGst = new FrmServicePoGST(ServiceNo);
                                ServicePoGst.Dock = DockStyle.None;
                                ServicePoGst.Location = new Point(1, 0);
                                ServicePoGst.StartPosition = FormStartPosition.CenterParent;
                                ServicePoGst.Show();
                                ServicePoGst.call();
                                ServicePoGst.BringToFront();

                            }
                            else
                            {
                                FrmServicePo ServicePo = new FrmServicePo(ServiceNo);
                                ServicePo.Dock = DockStyle.None;
                                ServicePo.Location = new Point(1, 0);
                                ServicePo.StartPosition = FormStartPosition.CenterParent;
                                ServicePo.Show();
                                ServicePo.call();
                                ServicePo.BringToFront();

                            }
                            this.Close();

                        }

                        else if (Type == "1115")
                        {

                            //String ServiceAmdNo = Convert.ToString(FlexGridSupSch[selectedRow, 2]);
                            //String ServiceAmdDate = SW.SWGet_Name("AmendServicePoDate", "Tbl_ServicePOAmdHd", "AmendServicePoNo", ServiceAmdNo);
                            //String ServiceGSTDate = "01/07/2017 0:00:00";
                            //this.Close();
                            //if (Convert.ToDateTime(ServiceAmdDate) >= Convert.ToDateTime(ServiceGSTDate))
                            //{
                            //    FrmServicePoAmendmentGST ServicePoAmendGst = new FrmServicePoAmendmentGST(ServiceAmdNo);
                            //    ServicePoAmendGst.Dock = DockStyle.None;
                            //    ServicePoAmendGst.Location = new Point(1, 0);
                            //    ServicePoAmendGst.StartPosition = FormStartPosition.CenterParent;
                            //    ServicePoAmendGst.Show();
                            //    ServicePoAmendGst.call();
                            //    ServicePoAmendGst.BringToFront();

                            //}
                            //this.Close();
                        }
                        Fill();


                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
