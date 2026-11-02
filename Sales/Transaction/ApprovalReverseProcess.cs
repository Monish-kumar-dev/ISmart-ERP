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

    public partial class ApprovalReverseProcess : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public ApprovalReverseProcess()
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
            SW.SetFunctionalrights("Marketing", "Approva lReverse Process");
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
            DataTable DT = BL.SelectApprovalReverse("FillApprovalReverse", s);
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridWoAmnd.Rows.Add();
                    GridWoAmnd[i + 1, 1] = DT.Rows[i]["Type"].ToString();
                    GridWoAmnd[i + 1, 4] = DT.Rows[i]["QuotationNo"].ToString();
                    string Date = SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", DT.Rows[i]["QuotationNo"].ToString());
                    if (string.IsNullOrEmpty(Date))
                    {
                        GridWoAmnd[i + 1, 5] = "";
                    }
                    else
                    {
                        GridWoAmnd[i + 1, 5] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                    }
                    GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerName"].ToString();
                    GridWoAmnd[i + 1, 7] = DT.Rows[i]["isApproved"].ToString();
                }
                SW.SWRowHeaderNocomp(GridWoAmnd);
          
            }                      
        }

        private void DisplayWODetails()
        {
       
                GridWoAmnd.Rows.Count = 1;
                string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                DataTable DT = BL.SelectApprovalReverse("FillApprovalReverse", s);
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridWoAmnd.Rows.Add();
                        GridWoAmnd[i + 1, 1] = DT.Rows[i]["Type"].ToString();
                        GridWoAmnd[i + 1, 4] = DT.Rows[i]["QuotationNo"].ToString();
                        string Date = SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", DT.Rows[i]["QuotationNo"].ToString());
                        if (string.IsNullOrEmpty(Date))
                        {
                            GridWoAmnd[i + 1, 5] = "";
                        }
                        else
                        {
                            GridWoAmnd[i + 1, 5] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                        }
                        GridWoAmnd[i + 1, 6] = DT.Rows[i]["CustomerName"].ToString();
                        GridWoAmnd[i + 1, 7] = DT.Rows[i]["isApproved"].ToString();
                    }
                    SW.SWRowHeaderNocomp(GridWoAmnd);
                }
              
            
        }

        private void WorkOrderAmendment_Approval_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Marketing", "Approva lReverse Process");
           // SW.FormClosing(e);
           // this.Close();
            e.Cancel = true;
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void GridWoAmnd_MouseClick(object sender, MouseEventArgs e)
        {
            // try
            //{
            //    if (GridWoAmnd.MouseRow > 0)
            //    {
            //        int selectedRow = GridWoAmnd.Row;
            //        if (selectedRow >= 1)
            //        {

                       
            //                String Docno = Convert.ToString(GridWoAmnd[selectedRow, 4]);
            //                String EnquiryDate = Convert.ToString(GridWoAmnd[selectedRow, 5]);

            //                String Type = Convert.ToString(GridWoAmnd[selectedRow, 1]);
            //                if (Type == "Customer Quotation")
            //                {
            //                    FrmCustomerQuot FeasibilityReview = new FrmCustomerQuot("", "", "", "", "", "", "", "",Docno);
            //                    FeasibilityReview.Dock = DockStyle.None;
            //                    FeasibilityReview.Location = new Point(1, 0);
            //                    FeasibilityReview.StartPosition = FormStartPosition.CenterScreen;
            //                    FeasibilityReview.Show();
            //                    FeasibilityReview.BringToFront();
            //                }
            //                DisplayWODetails();
                    

            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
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
            
                int Currentrow = GridWoAmnd.Row;
                String ReportName = Convert.ToString(GridWoAmnd[Currentrow, 7]);
                String Docno = Convert.ToString(GridWoAmnd[Currentrow, 4]);
                String Type = Convert.ToString(GridWoAmnd[Currentrow, 1]);
                if (Type == "Customer Quotation")
                {
                    FrmCustomerQuot FeasibilityReview = new FrmCustomerQuot("", "", "", "", "", "", "", "", Docno);
                    FeasibilityReview.Dock = DockStyle.None;
                    FeasibilityReview.Location = new Point(1, 0);
                    FeasibilityReview.StartPosition = FormStartPosition.CenterScreen;
                    FeasibilityReview.Show();
                    FeasibilityReview.BringToFront();
                }
                this.Close();
                //DisplayWODetails();
        }
    }
}
