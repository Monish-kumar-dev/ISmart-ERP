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
    public partial class FrmSubContractorApproval : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmSubContractorApproval()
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

        private void CboType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    DisplaySCPODetails();
               
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CboType_KeyDown(object sender, KeyEventArgs e)
        {
             e.Handled = true;
        }

        private void GridSCPO_MouseClick(object sender, MouseEventArgs e)
        {
             try
            {
                if (GridSCPO.MouseRow > 0)
                {
                    int selectedRow = GridSCPO.Row;
                    if (selectedRow >= 1)
                    {
                        //if (Convert.ToString(GridWoAmnd[selectedRow, 1]) != "")
                        //{
                        String Type = "";
                        if (GridSCPO.ColSel == 8)
                        {
                            Type = Convert.ToString(GridSCPO[selectedRow, 7]);
                            if (Type == "SubContractorPO")
                            {
                                String PONo = Convert.ToString(GridSCPO[selectedRow, 3]);
                                String PoDate = Convert.ToString(GridSCPO[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    FrmSCPOGST SCPO1 = new FrmSCPOGST(PONo);
                                    SCPO1.Dock = DockStyle.None;
                                    SCPO1.Location = new Point(1, 0);
                                    SCPO1.StartPosition = FormStartPosition.CenterParent;
                                    SCPO1.Show();
                                    SCPO1.call();
                                    SCPO1.BringToFront();
                                    DisplaySCPODetails();
                                    this.Close();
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
                                    DisplaySCPODetails();
                                    this.Close();
                                }
                            }

                            else if (Type == "SubContractorPOAmendment")
                            {
                                StrAction = "Update";
                                String AmndNo = Convert.ToString(GridSCPO[selectedRow, 3]);
                                  String PoDate = Convert.ToString(GridSCPO[selectedRow, 4]);
                                String POGSTDate = "01/07/2017 0:00:00";
                                if (Convert.ToDateTime(PoDate) >= Convert.ToDateTime(POGSTDate))
                                {
                                    FrmSCPOAmdGST SCPoAmend1 = new FrmSCPOAmdGST(AmndNo);
                                    SCPoAmend1.Dock = DockStyle.None;
                                    SCPoAmend1.Location = new Point(1, 0);
                                    SCPoAmend1.StartPosition = FormStartPosition.CenterParent;
                                    SCPoAmend1.Show();
                                    SCPoAmend1.call();
                                    SCPoAmend1.BringToFront();
                                    DisplaySCPODetails();
                                    this.Close();
                                }
                                else
                                {
                                    FrmSCPOAmd SCPoAmend = new FrmSCPOAmd(AmndNo);
                                    SCPoAmend.Dock = DockStyle.None;
                                    SCPoAmend.Location = new Point(1, 0);
                                    SCPoAmend.StartPosition = FormStartPosition.CenterParent;
                                    SCPoAmend.Show();
                                    SCPoAmend.call();
                                    SCPoAmend.BringToFront();
                                    DisplaySCPODetails();
                                    this.Close();
                                }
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

        private void FrmSubContractorApproval_Load(object sender, EventArgs e)
        {
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            SW.SWFormColor(this);
            SW.SetFunctionalrights("Purchase", "SubContractor PO Approval");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GridSCPO.Enabled = true;
            CboType.Focus();
            Process();
          
        }

        private void FrmSubContractorApproval_FormClosing(object sender, FormClosingEventArgs e)
        {
            SW.SetFunctionalrights("Purchase", "SubContractor PO Approval");
            SW.FormClosing(e);
            e.Cancel = true;
            SW.SWFormButtonStatus(this, "Exit");
        }

        public void Refresh(String Type)
        {
            DisplaySCPOAppDetails("Select");
        }

        private void DisplaySCPOAppDetails(String Type)
        {
            GridSCPO.Rows.Count = 1;
            DataTable DT = BL.SelectPOApp("FillUnApproveSCPO","","","","");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GridSCPO.Rows.Add();
                    GridSCPO[i + 1, 3] = DT.Rows[i]["PONo"].ToString();
                    string Date = DT.Rows[i]["PODt"].ToString();               
                    if (string.IsNullOrEmpty(Date))
                    {
                        GridSCPO[i + 1, 4] = "";
                    }
                    else
                    {
                        GridSCPO[i + 1, 4] = Convert.ToDateTime(Date).ToString("dd/MM/yyyy");
                    }
                    GridSCPO[i + 1, 5] = DT.Rows[i]["SCCode"].ToString();
                    GridSCPO[i + 1, 6] = DT.Rows[i]["SCName"].ToString();
                 //   GridPO[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DT.Rows[i]["CustomerCode"].ToString());
                    GridSCPO[i + 1, 7] = DT.Rows[i]["Type"].ToString();
                    GridSCPO[i + 1, 8] = "Select";
                }
                SW.SWRowHeaderNocomp(GridSCPO);
            }
        }

        private void DisplaySCPODetails()
        {
           
           
               
        }

        private void CboType_Enter(object sender, EventArgs e)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectSCPOApp("FillType", TxtPoNo.Text, TxtvendorCode.Text,MdlAuto.StrAccYear,"");
            if (Dt.Rows.Count > 0)
            {
                CboType.Items.Clear();
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    CboType.Items.Add(Dt.Rows[i]["Type"]);
                }
            }
        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "PO":
                    SW.SWComSearch("PurchaseCallSearch", "PurchaseSCPOApproval", "PO", MdlAuto.StrAccYear, CboType.Text, TxtvendorCode.Text, "", "", "", "", "", "");
                    break;
                case "Vendor":
                    SW.SWComSearch("PurchaseCallSearch", "PurchaseSCPOApprovalVendor", "Vendor", MdlAuto.StrAccYear, CboType.Text, TxtPoNo.Text, "", "", "", "", "", "");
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

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("PO");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPOApproval");
            FrmV.ShowDialog(this);
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {

                Callsearch("PO");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPOApproval");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPOApproval");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPOApproval");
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
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPOApproval");
                FrmV.ShowDialog(this);
                e.Handled = true;

            }
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Vendor");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "SCPOApproval");
            FrmV.ShowDialog(this);
        }

        private void button1_Click(object sender, EventArgs e)
        {
            CboType.SelectedIndex = -1;
            TxtvendorName.Clear();
            TxtvendorCode.Clear();
            TxtPoNo.Clear();
            GridSCPO.Rows.Count = 1;
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {

        }

        private void Process()
        {
            DataTable DtProcess = new DataTable();
            DtProcess = BL.SelectSCPOApp("Process", TxtPoNo.Text, TxtvendorCode.Text, MdlAuto.StrAccYear, CboType.Text);
            if (DtProcess.Rows.Count > 0)
            {
                GridSCPO.Rows.Count = 1;
                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {
                    GridSCPO.Rows.Add();
                    GridSCPO[i + 1, 3] = DtProcess.Rows[i]["PONo"].ToString();
                    GridSCPO[i + 1, 4] = (Convert.ToDateTime(DtProcess.Rows[i]["PODt"].ToString()).ToString("dd/MM/yyyy"));
                    GridSCPO[i + 1, 5] = DtProcess.Rows[i]["SCCode"].ToString();
                    GridSCPO[i + 1, 6] = DtProcess.Rows[i]["SCName"].ToString();
                    GridSCPO[i + 1, 7] = DtProcess.Rows[i]["Type"].ToString();
                    GridSCPO[i + 1, 8] = "Select";
                }
                SW.SWRowHeaderNocomp(GridSCPO);
            }
        }
        private void Btn_Click(object sender, EventArgs e)
        {

            Process();
        }

        private void Chkselectall_CheckedChanged(object sender, EventArgs e)
        {
            if (Chkselectall.Checked == true)
            {
                for (int i = 1; i < GridSCPO.Rows.Count; i++)
                {
                    GridSCPO.Cols[10].Caption = "Approval";
                    GridSCPO[i, 10] = true;
                }
            }
            else
            {
                for (int i = 1; i < GridSCPO.Rows.Count; i++)
                {
                    GridSCPO.Cols[10].Caption = "Approval";
                    GridSCPO[i, 10] = false;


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


                    GridSCPO.Enabled = true;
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

            for (int i = 0; i < GridSCPO.Rows.Count; i++)
            {
                String Approved = Convert.ToString(GridSCPO[i, 10]);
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
                    DRow["PoNo"] = Convert.ToString(GridSCPO[i, 3]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.SCPurchaseorderapproval(DtAllocate, "Insert", "");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                GridSCPO.Rows.Count = 1;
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
