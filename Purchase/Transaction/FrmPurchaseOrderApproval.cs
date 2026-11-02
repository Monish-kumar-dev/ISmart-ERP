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
    public partial class FrmPurchaseOrderApproval : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmPurchaseOrderApproval()
        {
            InitializeComponent();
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
            //DisplayWODetails();
            groupBox1.Focus();
            TxtPoNo.Focus();
            Process();
           // DisplayPODetails();
            //GridPO.AutoSizeCols();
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
                        if (GridPO.ColSel == 8)
                        {
                            Type = Convert.ToString(GridPO[selectedRow, 7]);
                            if (Type == "PurchaseOrder")
                            {
                                String PoNo = Convert.ToString(GridPO[selectedRow, 3]);
                                String PoDate = Convert.ToString(GridPO[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    FrmPOSupplierGST PO1 = new FrmPOSupplierGST(PoNo);
                                    PO1.Dock = DockStyle.None;
                                    PO1.Location = new Point(1, 0);
                                    PO1.StartPosition = FormStartPosition.CenterParent;
                                    PO1.Show();
                                    PO1.call();
                                    PO1.BringToFront();
                                    DisplayPODetails();
                                    this.Close();
                                }
                                else
                                {
                                    FrmPOSupplier PO = new FrmPOSupplier(PoNo);
                                    PO.Dock = DockStyle.None;
                                    PO.Location = new Point(1, 0);
                                    PO.StartPosition = FormStartPosition.CenterParent;
                                    PO.Show();
                                    PO.call();
                                    PO.BringToFront();
                                    DisplayPODetails();
                                    this.Close();
                                }
                            }

                            else if (Type == "PurchaseOrderAmendment")
                            {
                                StrAction = "Update";
                                String AmndNo = Convert.ToString(GridPO[selectedRow, 3]);
                                String PoDate = Convert.ToString(GridPO[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    FrmSuppPOAmdGST PoAmend1 = new FrmSuppPOAmdGST(AmndNo);
                                    PoAmend1.Dock = DockStyle.None;
                                    PoAmend1.Location = new Point(1, 0);
                                    PoAmend1.StartPosition = FormStartPosition.CenterParent;
                                    PoAmend1.Show();
                                    PoAmend1.call();
                                    PoAmend1.BringToFront();
                                    DisplayPODetails();
                                    this.Close();
                                }
                                else
                                {
                                    FrmSuppPOAmd PoAmend = new FrmSuppPOAmd(AmndNo);
                                    PoAmend.Dock = DockStyle.None;
                                    PoAmend.Location = new Point(1, 0);
                                    PoAmend.StartPosition = FormStartPosition.CenterParent;
                                    PoAmend.Show();
                                    PoAmend.call();
                                    PoAmend.BringToFront();
                                    DisplayPODetails();
                                    this.Close();
                                }
                            }

                            else if (Type == "Service PO" || Type=="ServicePO")
                            {
                                StrAction = "Update";
                                String PoNo = Convert.ToString(GridPO[selectedRow, 3]);
                                  String PoDate = Convert.ToString(GridPO[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    FrmServicePoGST PoAmend1 = new FrmServicePoGST(PoNo);
                                    PoAmend1.Dock = DockStyle.None;
                                    PoAmend1.Location = new Point(1, 0);
                                    PoAmend1.StartPosition = FormStartPosition.CenterParent;
                                    PoAmend1.Show();
                                    PoAmend1.call();
                                    PoAmend1.BringToFront();
                                    DisplayPODetails();
                                    this.Close();
                                }
                                else
                                {
                                    FrmServicePo PoAmend = new FrmServicePo(PoNo);
                                    PoAmend.Dock = DockStyle.None;
                                    PoAmend.Location = new Point(1, 0);
                                    PoAmend.StartPosition = FormStartPosition.CenterParent;
                                    PoAmend.Show();
                                    PoAmend.call();
                                    PoAmend.BringToFront();
                                    DisplayPODetails();
                                    this.Close();
                                }
                            }
                            else if (Type == "Service PoAmendment")
                            {
                                StrAction = "Update";
                                String SerPoNo = Convert.ToString(GridPO[selectedRow, 3]);
                                FrmServicePoAmendmentGST SerPoAmend = new FrmServicePoAmendmentGST(SerPoNo);
                                SerPoAmend.Dock = DockStyle.None;
                                SerPoAmend.Location = new Point(1, 0);
                                SerPoAmend.StartPosition = FormStartPosition.CenterParent;
                                SerPoAmend.Show();
                                SerPoAmend.call();
                                SerPoAmend.BringToFront();
                                DisplayPODetails();
                                this.Close();

                            }
                        }
                        //}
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
            SW.SetFunctionalrights("Purchase", "Supplier Po Approval");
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
           
                Callsearch("PO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POApproval");
                FrmV.ShowDialog(this);
           
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
              
                    Callsearch("PO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POApproval");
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
               
                    Callsearch("PO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POApproval");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
              
             
            }
        }

        private void TxtvendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
               
                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POApproval");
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
               
                    Callsearch("Vendor");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POApproval");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
               
            }
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {
           
                Callsearch("Vendor");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "POApproval");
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
                case "PO":
                    SW.SWComSearch("PurchaseCallSearch", "PurchasePOApproval", "PO", MdlAuto.StrAccYear, CboType.Text, TxtvendorCode.Text, "", "", "", "", "", "");
                    break;
                case "Vendor":
                    SW.SWComSearch("PurchaseCallSearch", "PurchasePOApprovalVendor", "Vendor", MdlAuto.StrAccYear, CboType.Text, TxtPoNo.Text, "", "", "", "", "", "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "PO":
                    TxtPoNo.Text = FrmViewNew.listvar;
                    break;
                case "Vendor":
                    TxtvendorCode.Text = FrmViewNew.listvar;
                    TxtvendorName.Text = FrmViewNew.ListSubVar;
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
            DtProcess = BL.SelectPOApp("Btnprocess", TxtPoNo.Text, TxtvendorCode.Text, CboType.Text, MdlAuto.StrAccYear);
            if (DtProcess.Rows.Count > 0)
            {
                GridPO.Rows.Count = 1;
                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {
                    GridPO.Rows.Add();
                    GridPO[i + 1, 3] = DtProcess.Rows[i]["PoNo"].ToString();
                    GridPO[i + 1, 4] = Convert.ToDateTime(DtProcess.Rows[i]["PoDate"].ToString());
                    GridPO[i + 1, 5] = DtProcess.Rows[i]["SupCode"].ToString();
                    GridPO[i + 1, 6] = DtProcess.Rows[i]["SupName"].ToString();
                    GridPO[i + 1, 7] = DtProcess.Rows[i]["Type"].ToString();
                    GridPO[i + 1, 8] = "Select";
                }
                SW.SWRowHeaderNocomp(GridPO);
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            CboType.Items.Clear();
            TxtvendorName.Clear();
            TxtvendorCode.Clear();
            TxtPoNo.Clear();
            GridPO.Rows.Count = 1;
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void Chkselectall_CheckedChanged(object sender, EventArgs e)
        {
            if (Chkselectall.Checked == true)
            {
                for (int i = 1; i < GridPO.Rows.Count; i++)
                {
                    GridPO.Cols[10].Caption = "Approval";
                    GridPO[i, 10] = true;
                }
            }
            else
            {
                for (int i = 1; i < GridPO.Rows.Count; i++)
                {
                    GridPO.Cols[10].Caption = "Approval";
                    GridPO[i, 10] = false;


                }
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                if (button2.Text == "&Submit")
                {
                    StrAction = "Save";


                    GridPO.Enabled = true;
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

            DtData.Columns.Add(new DataColumn("PoNo", typeof(String)));

            for (int i = 0; i < GridPO.Rows.Count; i++)
            {
                String Approved = Convert.ToString(GridPO[i, 10]);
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
                    DRow["PoNo"] = Convert.ToString(GridPO[i, 3]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.Purchaseorderapproval(DtAllocate, "Insert", "");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                GridPO.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                Process();
            
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            CboType.SelectedIndex = -1;
            TxtPoNo.Clear();
            TxtvendorCode.Clear();
            TxtvendorName.Clear();
            Process();
        }

    }
}
