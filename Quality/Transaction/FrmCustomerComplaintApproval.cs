using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Diagnostics;


namespace SWOT_MFG
{
    public partial class FrmCustomerComplaintApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmCustomerComplaintApproval(string EntryNo = "")
        {
            InitializeComponent();
           
           // Process();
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

        private void FrmPurchaseOrderApproval_Load(object sender, EventArgs e)
        {

            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Purchase", "Supplier Po Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridPO.Enabled = true;
            Process();
            groupBox1.Focus();
            TxtPoNo.Focus();
           
            
           
        }

        private void GridPO_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GridPO.MouseRow > 0)
                {
                    int selectedRow = GridPO.Row;
                    if (selectedRow >= 1)
                    {
                        //if (Convert.ToString(GridWoAmnd[selectedRow, 1]) != "")
                        //{
                        String Type = "";
                        if (GridPO.ColSel == 7)
                        {

                            Type = Convert.ToString(GridPO[selectedRow, 7]);

                            String EntryNo = Convert.ToString(GridPO[selectedRow, 1]);
                            String EntryDate = Convert.ToString(GridPO[selectedRow, 2]);

                            String S = "1";

                            FrmCustomerComplaint PO = new FrmCustomerComplaint(EntryNo);
                                PO.Dock = DockStyle.None;
                                PO.Location = new Point(1, 0);
                                PO.StartPosition = FormStartPosition.CenterParent;
                                PO.Show();
                                PO.BringToFront();
                                DisplayPODetails();
                                this.Close();
                            

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPurchaseOrderApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            //SW.SetFunctionalrights("Purchase", "Supplier Po Approval");
            SW.FormClosing(e);
            e.Cancel = true;
            //SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        public void Refresh(String Type)
        {
            DisplayPOAppDetails("Select");
        }

        private void DisplayPOAppDetails(String Type)
        {
            GridPO.Rows.Count = 1;
            DataTable DT = BL.SelectPOApp("FillUnApprovePO","","","","");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridPO.Rows.Add();
                    GridPO[i + 1, 3] = DT.Rows[i]["PoNo"].ToString();
                    string Date = DT.Rows[i]["PoDate"].ToString();               //SW.SWGet_Name("PoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[i]["WoNo"].ToString());
                    if (string.IsNullOrEmpty(Date))
                    {
                        GridPO[i + 1, 4] = "";
                    }
                    else
                    {
                        GridPO[i + 1, 4] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                    }
                    GridPO[i + 1, 5] = DT.Rows[i]["SupCode"].ToString();
                    GridPO[i + 1, 6] = DT.Rows[i]["SupName"].ToString();
                 //   GridPO[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                    GridPO[i + 1, 7] = DT.Rows[i]["Type"].ToString();
                    GridPO[i + 1, 8] = "Select";
                }
                SW.SWRowHeaderNocomp(GridPO);
            }
        }

        private void DisplayPODetails()
        {
            if (CboType.Text == "Select")
            {
                GridPO.Rows.Count = 1;
                DataTable DT = BL.SelectPOApp("FillUnApprovePO","","","","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPO.Rows.Add();
                        GridPO[i + 1, 3] = DT.Rows[i]["PoNo"].ToString();
                        GridPO[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["PoDate"].ToString()).ToString("dd/MM/yyyy"));
                        GridPO[i + 1, 5] = DT.Rows[i]["SupCode"].ToString();
                        GridPO[i + 1, 6] = DT.Rows[i]["SupName"].ToString();
                      //  GridPO[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        GridPO[i + 1, 7] = DT.Rows[i]["Type"].ToString();
                        GridPO[i + 1, 8] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPO);
                }
            }
            else if (CboType.Text == "Purchase Order")
            {
                GridPO.Rows.Count = 1;
                DataTable DT = BL.SelectPOApp("UnApprovePO","","","","");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPO.Rows.Add();
                        GridPO[i + 1, 3] = DT.Rows[i]["PoNo"].ToString();
                        GridPO[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["PoDate"].ToString());             //(Convert.ToDateTime(SW.SWGet_Name("WoDate", "Tbl_CustPo1Hd", "WoNo", DT.Rows[i]["WoNo"].ToString())).ToString("dd/MM/yyyy"));
                        GridPO[i + 1, 5] = DT.Rows[i]["SupCode"].ToString();
                        GridPO[i + 1, 6] = DT.Rows[i]["SupName"].ToString();
                       // GridPO[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        GridPO[i + 1, 7] = DT.Rows[i]["Type"].ToString();
                        GridPO[i + 1, 8] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPO);
                }
            }
            else if (CboType.Text == "Purchase Order Amendment")
            {
                GridPO.Rows.Count = 1;
                DataTable DT = BL.SelectPOApp("UnApprovePOAmd","","","","");

                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPO.Rows.Add();
                        GridPO[i + 1, 3] = DT.Rows[i]["PoAmdNo"].ToString();
                        GridPO[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["PoAmdDate"]).ToString("dd/MM/yyyy");
                        GridPO[i + 1, 5] = DT.Rows[i]["SupCode"].ToString();
                        GridPO[i + 1, 6] = DT.Rows[i]["SupName"].ToString();
                      //  GridPO[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        GridPO[i + 1, 7] = DT.Rows[i]["Type"].ToString();
                        GridPO[i + 1, 8] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPO);
                }
            }
            else 
            {
                GridPO.Rows.Count = 1;
                DataTable DT = BL.SelectPOApp("UnApproveServicePO","","","","");

                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        GridPO.Rows.Add();
                        GridPO[i + 1, 3] = DT.Rows[i]["ServicePoNo"].ToString();
                        GridPO[i + 1, 4] = Convert.ToDateTime(DT.Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                        GridPO[i + 1, 5] = DT.Rows[i]["SupCode"].ToString();
                        GridPO[i + 1, 6] = DT.Rows[i]["SupName"].ToString();
                        //  GridPO[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                        GridPO[i + 1, 7] = DT.Rows[i]["Type"].ToString();
                        GridPO[i + 1, 8] = "Select";
                    }
                    SW.SWRowHeaderNocomp(GridPO);
                }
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

        private void CboType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    DisplayPODetails();
               
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("EditEntryApp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustComplaintApproval");
                FrmV.ShowDialog(this);
           
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("EditEntryApp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustComplaintApproval");
                    FrmV.ShowDialog(this);
               

            }


            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                Callsearch("EditEntryApp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustComplaintApproval");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
              
             
            }
        }

        private void TxtvendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("EditWOApp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustComplaintApproval");
                FrmV.ShowDialog(this);
                   
               
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtvendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                Callsearch("EditWOApp");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustComplaintApproval");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
               
            }
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("EditWOApp");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustComplaintApproval");
                FrmV.ShowDialog(this);
           
        }

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {
          
        }

        private void TxtPoNo_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtvendorCode_Leave(object sender, EventArgs e)
        {
           
        }

        private void TxtvendorCode_Enter(object sender, EventArgs e)
        {
          
        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "EditEntryApp":
                    SW.SWComSearch("MarketingCallsearch2", "EditEntryApp", "EditEntryApp", TxtvendorCode.Text, "", "", "", "", "", "", "", "");
                    break;
                case "EditWOApp":
                    SW.SWComSearch("MarketingCallsearch2", "EditWOApp", "EditWOApp", TxtPoNo.Text, "", "", "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "EditEntryApp":
                    TxtPoNo.Text = FrmViewNew.listvar;
                    break;
                case "EditWOApp":
                    TxtvendorCode.Text = FrmViewNew.listvar;
                 
                    break;
            }
        }

        private void CboType_Enter(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectPOApp("FillType",TxtPoNo.Text,TxtvendorCode.Text, "",MdlAuto.StrAccYear);
            if (Dt.Rows.Count > 0)
            {
                CboType.Items.Clear();
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    CboType.Items.Add(Dt.Rows[i]["Type"]);
                }
            }
        }

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            Process();
        }
        private void Process()
        {
            DataTable DtProcess = new DataTable();
            DtProcess = BL.SelectCustomerComplaintApp("Btnprocess", TxtPoNo.Text, "", TxtvendorCode.Text, "", "");
            if (DtProcess.Rows.Count > 0)
            {
                GridPO.Rows.Count = 1;
                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {
                    GridPO.Rows.Add();
                    GridPO[i + 1, 1] = DtProcess.Rows[i]["EntryNo"].ToString();
                    GridPO[i + 1, 2] = Convert.ToDateTime(DtProcess.Rows[i]["EntryDate"].ToString());
                    GridPO[i + 1, 3] = DtProcess.Rows[i]["WoNo"].ToString();
                    GridPO[i + 1, 4] = Convert.ToDateTime(DtProcess.Rows[i]["WoDate"].ToString());
                    GridPO[i + 1, 5] = DtProcess.Rows[i]["CustomerCode"].ToString();
                    GridPO[i + 1, 6] = DtProcess.Rows[i]["CustomerName"].ToString();
                    GridPO[i + 1, 7] = "Select";
                    GridPO[i + 1, 8] = "";
                }
              
                SW.SWRowHeaderNocomp(GridPO);
            }
        }

        private void Process1()
        {
            DataTable DtProcess = new DataTable();
            DtProcess = BL.SelectPORegisterApp("Btnprocess1", TxtPoNo.Text, "", TxtvendorCode.Text, "", "");
            if (DtProcess.Rows.Count > 0)
            {
                GridPO.Rows.Count = 1;
                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {
                    GridPO.Rows.Add();
                    GridPO[i + 1, 1] = DtProcess.Rows[i]["EntryNo"].ToString();
                    GridPO[i + 1, 2] = Convert.ToDateTime(DtProcess.Rows[i]["EntryDate"].ToString());
                    GridPO[i + 1, 3] = DtProcess.Rows[i]["CustPoNo"].ToString();
                    GridPO[i + 1, 4] = Convert.ToDateTime(DtProcess.Rows[i]["CustPoDate"].ToString());
                    GridPO[i + 1, 5] = DtProcess.Rows[i]["CustomerCode"].ToString();
                    GridPO[i + 1, 6] = DtProcess.Rows[i]["CustomerName"].ToString();
                    GridPO[i + 1, 7] = DtProcess.Rows[i]["Value"].ToString();
                    GridPO[i + 1, 8] = "Select";
                    GridPO[i + 1, 9] = DtProcess.Rows[i]["Remarks"].ToString();
                }
                GridPO.Subtotal(AggregateEnum.Clear);
                for (int c = 6; c <= 8; c++)
                {

                    GridPO.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    GridPO.SubtotalPosition = SubtotalPositionEnum.BelowData;

                }
                SW.SWRowHeaderNocomp(GridPO);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            CboType.Items.Clear();
            TxtvendorCode.Clear();
            TxtPoNo.Clear();
            GridPO.Rows.Count = 1;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void ChkApproved_CheckedChanged(object sender, EventArgs e)
        {
            DataTable DtProcess = new DataTable();
            DtProcess = BL.SelectPORegisterApp("Btnprocess1", TxtPoNo.Text, "", TxtvendorCode.Text, "", "");
            if (DtProcess.Rows.Count > 0)
            {
                GridPO.Rows.Count = 1;
                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {
                    GridPO.Rows.Add();
                    GridPO[i + 1, 1] = DtProcess.Rows[i]["EntryNo"].ToString();
                    GridPO[i + 1, 2] = Convert.ToDateTime(DtProcess.Rows[i]["EntryDate"].ToString());
                    GridPO[i + 1, 3] = DtProcess.Rows[i]["CustPoNo"].ToString();
                    GridPO[i + 1, 4] = Convert.ToDateTime(DtProcess.Rows[i]["CustPoDate"].ToString());
                    GridPO[i + 1, 5] = DtProcess.Rows[i]["CustomerCode"].ToString();
                    GridPO[i + 1, 6] = DtProcess.Rows[i]["CustomerName"].ToString();
                    GridPO[i + 1, 7] = DtProcess.Rows[i]["Value"].ToString();
                    GridPO[i + 1, 8] = "Select";
                    GridPO[i + 1, 9] = DtProcess.Rows[i]["Remarks"].ToString();
                }
                GridPO.Subtotal(AggregateEnum.Clear);
                for (int c = 6; c <= 8; c++)
                {

                    GridPO.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    GridPO.SubtotalPosition = SubtotalPositionEnum.BelowData;

                }
                SW.SWRowHeaderNocomp(GridPO);
            }
        }

    }
}
