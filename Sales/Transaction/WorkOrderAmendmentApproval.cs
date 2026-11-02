using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{

    public partial class WorkOrderAmendment_Approval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public WorkOrderAmendment_Approval()
        {
           
            InitializeComponent();
            DisplayWOAppDetails("Select");
            this.Refresh();
            this.Load += new EventHandler(WorkOrderAmendment_Approval_Load);
        }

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

        private void WorkOrderAmendment_Approval_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Marketing", "Work Order Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridWoAmnd.Enabled = true;
            //DisplayWODetails();
            groupBox1.Focus();
            CboType.SelectedIndex = 0;
            DisplayWODetails();
            GridWoAmnd.AutoSizeCols();
        }
        public void Refresh(String Type)
        {
            DisplayWOAppDetails("Select");
        }

        private void DisplayWOAppDetails(String Type)
        {
            GridWoAmnd.Rows.Count = 1;
            DataTable DT = BL.SelectWOApp("FillUnApproveWO");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridWoAmnd.Rows.Add();
                    GridWoAmnd[i + 1, 3] = DT.Rows[i]["WoNo"].ToString();
                    string Date=SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[i]["WoNo"].ToString());
                    if (string.IsNullOrEmpty(Date))
                    {
                        GridWoAmnd[i + 1, 4] = "";
                    }
                    else
                    {
                        GridWoAmnd[i + 1, 4] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                    }
                    GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustPoNo"].ToString();
                    GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                    GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                    GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                    GridWoAmnd[i + 1, 9] = DT.Rows[i]["ExciseDutyAmt"].ToString();
                    GridWoAmnd[i + 1, 10] = DT.Rows[i]["SalesTaxAmt"].ToString();
                    GridWoAmnd[i + 1, 11] = DT.Rows[i]["ServiceTaxAmt"].ToString();
                    GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                    GridWoAmnd[i + 1, 13] = DT.Rows[i]["Type"].ToString();
                    GridWoAmnd[i + 1, 14] = "Select";
                }
                SW.SWRowHeaderNocomp(GridWoAmnd);
            }                      
        }

        private void DisplayWODetails()
        {
          
            if (CboType.Text == "Select")
            {
                GridWoAmnd.Rows.Count = 1;
                DataTable DT = BL.SelectWOApp("FillUnApproveWO");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridWoAmnd.Rows.Add();
                        GridWoAmnd[i + 1, 3] = DT.Rows[i]["WoNo"].ToString();
                        GridWoAmnd[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["WoDate"].ToString()).ToString("dd/MM/yyyy"));
                        GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustPoNo"].ToString();
                        GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                        GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                        GridWoAmnd[i + 1, 9] = DT.Rows[i]["ExciseDutyAmt"].ToString();
                        GridWoAmnd[i + 1, 10] = DT.Rows[i]["SalesTaxAmt"].ToString();
                        GridWoAmnd[i + 1, 11] = DT.Rows[i]["ServiceTaxAmt"].ToString();
                        GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                        GridWoAmnd[i + 1, 13] = DT.Rows[i]["Type"].ToString();
                        GridWoAmnd[i + 1, 14] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridWoAmnd);
                }
            }
            else if (CboType.Text == "Work Order")
            {
                GridWoAmnd.Rows.Count = 1;
                DataTable DT = BL.SelectWOApp("UnApproveWO");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridWoAmnd.Rows.Add();
                        GridWoAmnd[i + 1, 3] = DT.Rows[i]["WoNo"].ToString();
                        GridWoAmnd[i + 1, 4] = (Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[i]["WoNo"].ToString())).ToString("dd/MM/yyyy"));
                        GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustPoNo"].ToString();
                        GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                        GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());

                        GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                        GridWoAmnd[i + 1, 9] = DT.Rows[i]["ExciseDutyAmt"].ToString();
                        GridWoAmnd[i + 1, 10] = DT.Rows[i]["SalesTaxAmt"].ToString();
                        GridWoAmnd[i + 1, 11] = DT.Rows[i]["ServiceTaxAmt"].ToString();


                        GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                        GridWoAmnd[i + 1, 13] = DT.Rows[i]["Type"].ToString();
                        GridWoAmnd[i + 1, 14] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridWoAmnd);
                }
            }
            else
            {
                GridWoAmnd.Rows.Count = 1;
                DataTable DT = BL.SelectWOApp("UnApproveWOAmd");

                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridWoAmnd.Rows.Add();
                        GridWoAmnd[i + 1, 3] = DT.Rows[i]["WoAmendmentNo"].ToString();
                        GridWoAmnd[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["AmendmentDate"]).ToString("dd/MM/yyyy");
                        GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustOrderNo"].ToString();
                        GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                        GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());

                        GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                        GridWoAmnd[i + 1, 9] = DT.Rows[i]["EdAmt"].ToString();
                        GridWoAmnd[i + 1, 10] = DT.Rows[i]["TaxAmt"].ToString();
                        GridWoAmnd[i + 1, 11] = DT.Rows[i]["SerTaxAmt"].ToString();

                        GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                        GridWoAmnd[i + 1, 13] = DT.Rows[i]["Type"].ToString();
                        GridWoAmnd[i + 1, 14] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridWoAmnd);
                }
            }
        }

        private void WorkOrderAmendment_Approval_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Work Order Approval");
            SW.FormClosing(e);
            e.Cancel = true;
          //  SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void GridWoAmnd_MouseClick(object sender, MouseEventArgs e)
        {
             try
            {
                if (GridWoAmnd.MouseRow > 0)
                {
                    int selectedRow = GridWoAmnd.Row;
                    if (selectedRow >= 1)
                    {

                        String Type = "";
                        if (GridWoAmnd.ColSel == 14)
                        {
                            Type = Convert.ToString(GridWoAmnd[selectedRow, 13]);
                            if (Type == "WorkOrder")
                            {

                                String WoNo = Convert.ToString(GridWoAmnd[selectedRow, 3]);
                                String PoDate = Convert.ToString(GridWoAmnd[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    WorkOrderGST Work1 = new WorkOrderGST(WoNo);
                                    //Work1.Dock = DockStyle.None;
                                    //Work1.Location = new Point(1, 0);
                                    // Work1.ShowDialog();
                            
                                    Work1.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                                    //Work1.Location = new Point(1, 0);
                                   Work1.Location = new System.Drawing.Point((WorkOrderGST.ActiveForm.Location.X + WorkOrderGST.ActiveForm.Width / 2) - (Work1.Width / 2), (WorkOrderGST.ActiveForm.Location.Y + WorkOrderGST.ActiveForm.Height / 2) - (Work1.Height / 2));
                                    Work1.Show(WorkOrderGST.ActiveForm);
                                    Work1.call();
                                    //Work1.BringToFront();
                                    //Work1.StartPosition = FormStartPosition.CenterParent;
                                    DisplayWODetails();
                                    this.Close();
                                }
                                else
                                {
                                    WorkOrder Work = new WorkOrder(WoNo);
                                    Work.Dock = DockStyle.None;
                                    Work.Location = new Point(1, 0);
                                    Work.StartPosition = FormStartPosition.CenterParent;
                                    Work.Show();
                                    Work.call();
                                    Work.BringToFront();
                                    DisplayWODetails();
                                    this.Close();
                                }

                            }

                            else if (Type == "WorkOrderAmendment")
                            {
                                StrAction = "Update";
                                String AmndNo = Convert.ToString(GridWoAmnd[selectedRow, 3]);
                                String PoDate = Convert.ToString(GridWoAmnd[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    WorkOrderAmendMentGST WoAmend1 = new WorkOrderAmendMentGST(AmndNo);
                                    WoAmend1.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                                    WoAmend1.Location = new Point(1, 0);
                                    //WoAmend1.Location = new System.Drawing.Point((WorkOrderAmendMentGST.ActiveForm.Location.X + WorkOrderAmendMentGST.ActiveForm.Width / 2) - (WoAmend1.Width / 2), (WorkOrderAmendMentGST.ActiveForm.Location.Y + WorkOrderAmendMentGST.ActiveForm.Height / 2) - (WoAmend1.Height / 2));
                                    WoAmend1.Show(WorkOrderAmendMentGST.ActiveForm);
                                    WoAmend1.call();
                                    //WoAmend1.Dock = DockStyle.None;
                                    //WoAmend1.Location = new Point(1, 0);
                                    //WoAmend1.StartPosition = FormStartPosition.CenterParent;
                                    //WoAmend1.Show();
                                    //WoAmend1.call();
                                   // WoAmend1.BringToFront();
                                    DisplayWODetails();
                                    this.Close();
                                }
                                else
                                {
                                    WorkOrderAmendMent WoAmend = new WorkOrderAmendMent(AmndNo);
                                    WoAmend.Dock = DockStyle.None;
                                    WoAmend.Location = new Point(1, 0);
                                    WoAmend.StartPosition = FormStartPosition.CenterParent;
                                    WoAmend.Show();
                                    WoAmend.call();
                                    WoAmend.BringToFront();
                                    DisplayWODetails();
                                    this.Close();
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

        private void CboType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                DisplayWODetails();
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";

                    //String Temp = "";
                    //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "Item Approval", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                    //if (Temp == "")
                    //{
                    //    MdlAuto.StrUpate = "0";
                    //}
                    //else
                    //{
                    //    MdlAuto.StrUpate = "1";
                    //}

                    //if (MdlAuto.StrUpate == "0")
                    //{
                    //    MessageBox.Show("Save Not Alloewd", SW.strCompanyName);
                    //    return;
                    //}

                    //SW.SetFunctionalrights("Production", "BOM Approval");
                    //SW.SWTxtBoxReadOnlyFalse(this);
                    //SW.SWFormButtonStatus(this, StrAction);
                    GridWoAmnd.Enabled = true;
                    if (MessageBox.Show("Do you want to Save the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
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

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            int j = 1;

            DtData.Columns.Add(new DataColumn("WoNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("WorkOrderDate", typeof(String)));
            //DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(String)));
            //DtData.Columns.Add(new DataColumn("CustomerCode", typeof(String)));
            //DtData.Columns.Add(new DataColumn("CustomerName", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Type", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Approval", typeof(String)));
            //DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
          
            for (int i = 0; i < GridWoAmnd.Rows.Count; i++)
            {
                String Approved = Convert.ToString(GridWoAmnd[i,16]);
                String ChkApproved;
                if (Approved == "True")
                {
                    ChkApproved = "1";
                }
                else
                {
                    ChkApproved = "0";
                }
                if (ChkApproved == "1")
                {
                    DRow = DtData.NewRow();
                    DRow["WoNo"] = Convert.ToString(GridWoAmnd[i, 3]);
                    //DRow["WorkOrderDate"] = Convert.ToString(GridWoAmnd[i, 4]);
                    //DRow["CustomerOrderNo"] = Convert.ToString(GridWoAmnd[i, 5]);
                    //DRow["Approval"] = ChkApproved;
                    //DRow["CustomerCode"] = Convert.ToString(GridWoAmnd[i, 6]);
                    //DRow["CustomerName"] = Convert.ToString(GridWoAmnd[i, 7]);
                    //DRow["Type"] = Convert.ToString(GridWoAmnd[i, 8]);
                    //DRow["Remarks"] = Convert.ToString(GridWoAmnd[i, 10]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.workorderapproval(DtAllocate, "Insert", "");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //{
                //    String ApprovedBy = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                //    if (ApprovedBy != "")
                //    {
                //        LoadReport(ApprovedBy);
                //    }
                //    DataTable DtUser = new DataTable();
                //    DtUser = BL.BOMApproval(DtAllocate, "UserId", "");
                //    if (DtUser.Rows.Count > 0)
                //    {
                //        for (int i = 0; i < DtUser.Rows.Count; i++)
                //        {
                //            String UserId = DtUser.Rows[i]["UserID"].ToString();
                //            if (UserId != "")
                //            {
                //                DataTable DtUser1 = new DataTable();
                //                DtUser1 = BL.BOMApproval(DtAllocate, "Mail", DtUser.Rows[i]["UserID"].ToString());
                //                if (DtUser1.Rows.Count > 0)
                //                {
                //                    for (int k = 0; k < DtUser1.Rows.Count; k++)
                //                    {
                //                        ApproveditemUser = ApproveditemUser + "Item " + " " + (k + 1) + ":" + " " + DtUser1.Rows[k]["ItemCode"].ToString() + "  " + "---->" + DtUser1.Rows[k]["ItemName"].ToString() + Environment.NewLine;
                //                    }
                //                }
                //                String Employ = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", DtUser.Rows[i]["UserID"].ToString());
                //                String MailId = SW.SWGet_Name("Email1", "Tbl_EmployeeMaster", "EmployeeCode", Employ);
                //                if (MailId != "")
                //                {
                //                    LoadReport1(MailId);
                //                }
                //            }
                //        }
                //    }
                //    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //}

                GridWoAmnd.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Production", "BOM Approval");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //DisplayBOMDetails();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void GridWoAmnd_Click(object sender, EventArgs e)
        {

        }

        private void GridWoAmnd_PaddingChanged(object sender, EventArgs e)
        {

        }
    }
}
