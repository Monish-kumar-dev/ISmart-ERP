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
    public partial class FrmNonAccountsPurchaseBillApproval : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmNonAccountsPurchaseBillApproval()
        {
            InitializeComponent();
        }

       public void DisplayPurchaseBill()
        {
            FlxPBillApproval.Rows.Count = 1;
            DataTable DT = BL.SelectNonAccPurDetails(TxtvendorCode.Text, "PurchaseBillApproval", "", "", "", "", "", "", "", "");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    FlxPBillApproval.Rows.Add();
                    FlxPBillApproval[i + 1, 3] = DT.Rows[i]["VoucherNo"].ToString();
                    FlxPBillApproval[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy"));
                    FlxPBillApproval[i + 1, 5] = DT.Rows[i]["PartyCode"].ToString();
                    FlxPBillApproval[i + 1, 6] = DT.Rows[i]["PartyName"].ToString();
                    FlxPBillApproval[i + 1, 7] = DT.Rows[i]["BillNo"].ToString();
                    FlxPBillApproval[i + 1, 8] = Convert.ToDateTime(DT.Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                    FlxPBillApproval[i + 1, 9] = DT.Rows[i]["BillAmount"].ToString();
                    FlxPBillApproval[i + 1, 10] = DT.Rows[i]["LocationCode"].ToString();
                    FlxPBillApproval[i + 1, 11] = DT.Rows[i]["PurchaseBillType"].ToString();
                    FlxPBillApproval[i + 1, 12] = DT.Rows[i]["NBillTypeNo"].ToString();
                    FlxPBillApproval[i + 1, 13] = "Select";
                }
                SW.SWRowHeaderNocomp(FlxPBillApproval);
            }
        }
        private void FlxPBillApproval_MouseClick(object sender, MouseEventArgs e)
        {
           try
            {
                if (FlxPBillApproval.MouseRow > 0)
                {
                    int selectedRow = FlxPBillApproval.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlxPBillApproval[selectedRow, 3]) != "")
                        {
                            if (FlxPBillApproval.ColSel == 13)
                            {
                                String VoucherNo1 = Convert.ToString(FlxPBillApproval[selectedRow, 3]);
                                FrmNonAccountsPurchesBillEntryGST PurchesBillEntryGST = new FrmNonAccountsPurchesBillEntryGST(VoucherNo1);
                                PurchesBillEntryGST.Dock = DockStyle.None;
                                PurchesBillEntryGST.Location = new Point(1, 0);
                                PurchesBillEntryGST.StartPosition = FormStartPosition.CenterParent;
                                PurchesBillEntryGST.ShowDialog();
                                PurchesBillEntryGST.BringToFront();
                                DisplayPurchaseBill();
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

        private void FrmPurchaseBillApproval_Load(object sender, EventArgs e)
        {
            FlxPBillApproval.Enabled = true;
            SW.SetFunctionalrights("Accounts", "Non Accounts Purcahse Bill Approval");
            DisplayPurchaseBill();
            groupBox1.Focus();
            FlxPBillApproval.AutoSizeCols();
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSelect.Checked == true)
            {
                for (int i = 0; i < FlxPBillApproval.Rows.Count - 1; i++)
                {
                    FlxPBillApproval[i + 1, 14] = true;
                   
                }
            }
            else
            {
                for (int i = 0; i < FlxPBillApproval.Rows.Count - 1; i++)
                {
                    FlxPBillApproval[i + 1, 14] = false;
                }
            }
        }


        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                
                case "Vendor":
                    TxtvendorCode.Text = FrmView.listvar;
                    TxtvendorName.Text = FrmView.ListSubVar;
                    DisplayPurchaseBill();
                    break;
            }
        }

        public void Callsearch(string _strOpt)
        {
           
            switch (_strOpt)
            {
                case "Vendor":
                    SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_PurchaseBillHd where  Status='Pending'", "Vendor", "PartyCode", "PartyName", this, "where", "Party Code", "PartyName", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        private void TxtvendorCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Vendor");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNonAccountsPurchaseBillApproval");
            FrmV.ShowDialog(this);
        }

        private void TxtvendorCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Vendor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNonAccountsPurchaseBillApproval");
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

        private void TxtvendorCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Vendor");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmNonAccountsPurchaseBillApproval");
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                int Count = 0;
                int RowCount = FlxPBillApproval.Rows.Count;
                int j = 0, i = 0;
                while (j < RowCount - 1)
                {
                    if (Convert.ToBoolean(FlxPBillApproval[j + 1, 14]) != true)
                    {
                        Count = Count + 1;
                        j = j + 1;
                    }
                    else
                    {
                        j = j + 1;
                    }
                }
                if (RowCount != Count + 1)
                {
                    while (i < RowCount - 1)
                    {
                        if (Convert.ToBoolean(FlxPBillApproval[i + 1, 14]) != true)
                        {
                            FlxPBillApproval.Rows.Remove(FlxPBillApproval.Rows[i + 1]);
                            RowCount = FlxPBillApproval.Rows.Count;
                            SW.SWRowHeaderNocomp(FlxPBillApproval);
                        }
                        else
                        {
                            i = i + 1;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Select Any one to Approval");
                    FlxPBillApproval.Col = 14;
                    return;
                }




                if (BtnSubmit.Text == "&Approve")
                {
                    StrAction = "Save";
                    SW.SWTxtBoxReadOnlyFalse(this);
                    SW.SWFormButtonStatus(this, StrAction);
                    FlxPBillApproval.Enabled = true;
                    if (MessageBox.Show("Do you want to approve the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        DisplayPurchaseBill();
                        BtnEnable();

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

            DtData.Columns.Add(new DataColumn("VoucherNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("VoucherDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartyCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartyName", typeof(String)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("BillDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("BillAmount", typeof(String)));
            DtData.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("Status", typeof(Boolean)));

            for (int i = 0; i < FlxPBillApproval.Rows.Count; i++)
            {
                String Approved = Convert.ToString(FlxPBillApproval[i, 14]);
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
                    DRow["VoucherNo"] = Convert.ToString(FlxPBillApproval[i, 3]);
                    DRow["VoucherDate"] = Convert.ToString(FlxPBillApproval[i, 4]);
                    DRow["PartyCode"] = Convert.ToString(FlxPBillApproval[i, 5]);
                    DRow["PartyName"] = Convert.ToString(FlxPBillApproval[i, 6]);
                    DRow["BillNo"] = Convert.ToString(FlxPBillApproval[i, 7]);
                    DRow["BillDate"] = Convert.ToString(FlxPBillApproval[i, 8]);
                    DRow["BillAmount"] = Convert.ToString(FlxPBillApproval[i, 9]);
                    DRow["LocationCode"] = Convert.ToString(FlxPBillApproval[i, 10]);
                    DRow["Status"] = Convert.ToString(FlxPBillApproval[i, 14]);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                    j++;
                }
            }

            DtInsert = BL.PurchaseBillApproval(DtAllocate, "Insert");

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);


                FlxPBillApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            try
            {
                FlxPBillApproval.Rows.Count = 1;
                DataTable DT = BL.SelectNonAccPurDetails("", "FillGrid", "", "", "", "", TxtvendorCode.Text, "", "", "");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxPBillApproval.Rows.Add();
                        FlxPBillApproval[i + 1, 3] = DT.Rows[i]["VoucherNo"].ToString();
                        FlxPBillApproval[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy"));
                        FlxPBillApproval[i + 1, 5] = DT.Rows[i]["PartyCode"].ToString();
                        FlxPBillApproval[i + 1, 6] = DT.Rows[i]["PartyName"].ToString();
                        FlxPBillApproval[i + 1, 7] = DT.Rows[i]["BillNo"].ToString();
                        FlxPBillApproval[i + 1, 8] = DT.Rows[i]["BillDate"].ToString();
                        FlxPBillApproval[i + 1, 9] = DT.Rows[i]["BillAmount"].ToString();
                        FlxPBillApproval[i + 1, 10] = DT.Rows[i]["LocationCode"].ToString();
                        FlxPBillApproval[i + 1, 11] = DT.Rows[i]["PurchaseBillType"].ToString();
                        FlxPBillApproval[i + 1, 12] = DT.Rows[i]["NBillTypeNo"].ToString();
                        FlxPBillApproval[i + 1, 13] = "Select";

                    }
                    SW.SWRowHeaderNocomp(FlxPBillApproval);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtvendorCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void BtnEnable()
        {
            if (FlxPBillApproval.Rows.Count == 1)
            {
                BtnSubmit.Hide();
            }
            else
            {
                BtnSubmit.Visible = true;

            }

        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            ChkSelect.Checked = false;
            TxtvendorCode.Clear();
            TxtvendorName.Clear();
            try
            {
                FlxPBillApproval.Rows.Count = 1;
                DataTable DT = BL.SelectNonAccPurDetails("", "Refresh", "", "", "", "", "", "", "", "");
                if (DT.Rows.Count > 0)
                {
                    for (int i = 0; i < DT.Rows.Count; i++)
                    {
                        FlxPBillApproval.Rows.Add();
                        FlxPBillApproval[i + 1, 3] = DT.Rows[i]["VoucherNo"].ToString();
                        FlxPBillApproval[i + 1, 4] = (Convert.ToDateTime(DT.Rows[i]["VoucherDate"].ToString()).ToString("dd/MM/yyyy"));
                        FlxPBillApproval[i + 1, 5] = DT.Rows[i]["PartyCode"].ToString();
                        FlxPBillApproval[i + 1, 6] = DT.Rows[i]["PartyName"].ToString();
                        FlxPBillApproval[i + 1, 7] = DT.Rows[i]["BillNo"].ToString();
                        FlxPBillApproval[i + 1, 8] = Convert.ToDateTime(DT.Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                        FlxPBillApproval[i + 1, 9] = DT.Rows[i]["BillAmount"].ToString();
                        FlxPBillApproval[i + 1, 10] = DT.Rows[i]["LocationCode"].ToString();
                        FlxPBillApproval[i + 1, 11] = DT.Rows[i]["PurchaseBillType"].ToString();
                        FlxPBillApproval[i + 1, 12] = DT.Rows[i]["NBillTypeNo"].ToString();
                        FlxPBillApproval[i + 1, 13] = "Select";
                    }
                    SW.SWRowHeaderNocomp(FlxPBillApproval);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SetFunctionalrights("Accounts", "Non Accounts Purcahse Bill Approval");
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                FlxPBillApproval.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                DisplayPurchaseBill();
                BtnEnable();
            }
        }

    }
}
