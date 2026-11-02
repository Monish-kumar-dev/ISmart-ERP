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

    public partial class CustomerQuotationNotification : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int Flage = 0;
        public CustomerQuotationNotification()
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
           // SW.SetFunctionalrights("Marketing", "Customer Quotation Notification");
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
            string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
            DataTable DT = BL.SelectEnquiryAssign("FillUnApproveQuotationNOtifi", s);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridWoAmnd.Rows.Add();
                    GridWoAmnd[i + 1, 3] = DT.Rows[i]["QuotationNo"].ToString();
                    string Date = SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", DT.Rows[i]["QuotationNo"].ToString());
                    if (string.IsNullOrEmpty(Date))
                    {
                        GridWoAmnd[i + 1, 4] = "";
                    }
                    else
                    {
                        GridWoAmnd[i + 1, 4] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                    }
                    GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustomerName"].ToString();
                    GridWoAmnd[i + 1, 6] = DT.Rows[i]["isApproved"].ToString();
                   // GridWoAmnd[i + 1, 7] = Convert.ToDateTime(DT.Rows[i]["DueDate"].ToString()).ToString("dd/MM/yyyy");
                    //GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustPoNo"].ToString();
                    //GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                    //GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                    //GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                    //GridWoAmnd[i + 1, 9] = DT.Rows[i]["ExciseDutyAmt"].ToString();
                    //GridWoAmnd[i + 1, 10] = DT.Rows[i]["SalesTaxAmt"].ToString();
                    //GridWoAmnd[i + 1, 11] = DT.Rows[i]["ServiceTaxAmt"].ToString();
                    //GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                    //GridWoAmnd[i + 1, 13] = DT.Rows[i]["Type"].ToString();
                    //GridWoAmnd[i + 1, 15] = "Select";
                }
                SW.SWRowHeaderNocomp(GridWoAmnd);
            }                      
        }

        private void DisplayWODetails()
        {
       
                GridWoAmnd.Rows.Count = 1;
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                DataTable DT = BL.SelectEnquiryAssign("FillUnApproveQuotationNOtifi", s);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridWoAmnd.Rows.Add();
                        GridWoAmnd[i + 1, 3] = DT.Rows[i]["QuotationNo"].ToString();
                        string Date = SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", DT.Rows[i]["QuotationNo"].ToString());
                        if (string.IsNullOrEmpty(Date))
                        {
                            GridWoAmnd[i + 1, 4] = "";
                        }
                        else
                        {
                            GridWoAmnd[i + 1, 4] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                        }
                        GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustomerName"].ToString();
                        GridWoAmnd[i + 1, 6] = DT.Rows[i]["isApproved"].ToString();                        
                       // GridWoAmnd[i + 1, 7] = Convert.ToDateTime(DT.Rows[i]["DueDate"].ToString()).ToString("dd/MM/yyyy");
                        //GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                        //GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        //GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                        //GridWoAmnd[i + 1, 9] = DT.Rows[i]["ExciseDutyAmt"].ToString();
                        //GridWoAmnd[i + 1, 10] = DT.Rows[i]["SalesTaxAmt"].ToString();
                        //GridWoAmnd[i + 1, 11] = DT.Rows[i]["ServiceTaxAmt"].ToString();
                        //GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                        //GridWoAmnd[i + 1, 15] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridWoAmnd);
                }
            
        }

        private void WorkOrderAmendment_Approval_FormClosing(object sender, FormClosingEventArgs e)
        {
            //SW.SetFunctionalrights("Marketing", "Customer Quotation Notification");
           // SW.FormClosing(e);
           // this.Close();
            e.Cancel = true;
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
                            String EnquiryNo = Convert.ToString(GridWoAmnd[selectedRow, 3]);
                            String EnquiryDate = Convert.ToString(GridWoAmnd[selectedRow, 4]);
                            FrmCustomerQuot Work1 = new FrmCustomerQuot(EnquiryNo);
                            Work1.Dock = DockStyle.None;
                            Work1.StartPosition = System.Windows.Forms.FormStartPosition.Manual;
                            Work1.Location = new System.Drawing.Point((CustEnquiry.ActiveForm.Location.X + CustEnquiry.ActiveForm.Width / 2) - (Work1.Width / 2), (CustEnquiry.ActiveForm.Location.Y + CustEnquiry.ActiveForm.Height / 2) - (Work1.Height / 2));
                            Work1.Show(CustEnquiry.ActiveForm);
                            Work1.call();
                            Work1.BringToFront();
                            //Work1.Location = new Point(1, 0);
                            //Work1.Show();
                            //Work1.call();
                            //Work1.BringToFront();
                            //Work1.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;

                            
                            DisplayWODetails();
                         //   this.Close();
                           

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

            DtData.Columns.Add(new DataColumn("EnquiryNo", typeof(String)));
          
            for (int i = 0; i < GridWoAmnd.Rows.Count; i++)
            {
                String Approved = Convert.ToString(GridWoAmnd[i,15]);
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
                    DRow["EnquiryNo"] = Convert.ToString(GridWoAmnd[i, 3]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.Quotationapproval(DtAllocate, "Insert", "");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridWoAmnd.Rows.Count = 1;
                SW.SWCntrlsClear(this);              
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void GridWoAmnd_Click(object sender, EventArgs e)
        {
            if (GridWoAmnd.ColSel == 6)
            {
                int Currentrow = GridWoAmnd.Row;
                String ReportName = Convert.ToString(GridWoAmnd[Currentrow, 6]);
                String QuotationNo = Convert.ToString(GridWoAmnd[Currentrow, 3]);
                if (ReportName == "Approved")
                {
                    if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        string strFormula = "({Tbl_QuotationHd.QuotationNo} = '" + QuotationNo.ToString() + "')";
                        FrmRptView frmrep1 = new FrmRptView("Reports\\CustomerQuotation.rpt", strFormula, "all", "", "", 0, "");
                        frmrep1.Show();
                        Flage = 1;
                    }
                    //string ScreenNAme="Customer Quotation Notification";
                         SW.SWExecuteQuery("insert into Tbl_nodifiedscreens(Docno,DocType,Flage)values('" + QuotationNo + "','" + "Customer Quotation Notification" + "','" + Flage + "' )");
                }
                else if (ReportName == "Modified")
                {
                    FrmCustomerQuot FeasibilityReview = new FrmCustomerQuot("", "", "", "", "", "", "", QuotationNo);
                    FeasibilityReview.Dock = DockStyle.None;
                    FeasibilityReview.Location = new Point(1, 0);
                    FeasibilityReview.StartPosition = FormStartPosition.CenterScreen;
                    FeasibilityReview.Show();
                    FeasibilityReview.BringToFront();
                    SW.SWExecuteQuery("insert into Tbl_nodifiedscreens(Docno,DocType,Flage)values('" + QuotationNo + "','" + "Customer Quotation Notification" + "','" + Flage + "' )");
                }
                GridWoAmnd.Rows.Count = 1;
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                DataTable DT = BL.SelectEnquiryAssign("FillUnApproveQuotationNOtifi", s);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridWoAmnd.Rows.Add();
                        GridWoAmnd[i + 1, 3] = DT.Rows[i]["QuotationNo"].ToString();
                        string Date = SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", DT.Rows[i]["QuotationNo"].ToString());
                        if (string.IsNullOrEmpty(Date))
                        {
                            GridWoAmnd[i + 1, 4] = "";
                        }
                        else
                        {
                            GridWoAmnd[i + 1, 4] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                        }
                        GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustomerName"].ToString();
                        GridWoAmnd[i + 1, 6] = DT.Rows[i]["isApproved"].ToString();
                        // GridWoAmnd[i + 1, 7] = Convert.ToDateTime(DT.Rows[i]["DueDate"].ToString()).ToString("dd/MM/yyyy");
                        //GridWoAmnd[i + 1, 5] = DT.Rows[i]["CustPoNo"].ToString();
                        //GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerCode"].ToString();
                        //GridWoAmnd[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        //GridWoAmnd[i + 1, 8] = DT.Rows[i]["Amount"].ToString();
                        //GridWoAmnd[i + 1, 9] = DT.Rows[i]["ExciseDutyAmt"].ToString();
                        //GridWoAmnd[i + 1, 10] = DT.Rows[i]["SalesTaxAmt"].ToString();
                        //GridWoAmnd[i + 1, 11] = DT.Rows[i]["ServiceTaxAmt"].ToString();
                        //GridWoAmnd[i + 1, 12] = DT.Rows[i]["TaxTotal"].ToString();
                        //GridWoAmnd[i + 1, 13] = DT.Rows[i]["Type"].ToString();
                        //GridWoAmnd[i + 1, 15] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridWoAmnd);
                }                      
            }
        }
    }
}
