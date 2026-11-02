using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class PrintBarCode : Form
    {

        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable DS = new DataTable();
        String StrAction, ErrorResult;
        ReportDocument RptOut = new ReportDocument();

        public PrintBarCode()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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
        private void PrintBarCode_Load(object sender, EventArgs e)
        {
            CmbScreen.SelectedIndex = 0;
        }
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                case "GRNNO":
                    SW.SWComSearch("BarCodeCallsearch", "BCGRNO", "GRNNO", "", "", "", "", "", "", "", "", "");
                    break;

                case "Item":
                    SW.SWComSearch("BarCodeCallsearch", "BCITEM", "Item", TxtGrnNo.Text, "", "", "", "", "", "", "", "");
                    break;
                 case "LOT":
                    SW.SWComSearch("BarCodeCallsearch", "BCLOT", "LOT", TxtGrnNo.Text, txtItemcode.Text, "", "", "", "", "", "", "");
                    break;
                 case "EntryNo":
                    SW.SWComSearch("BarCodeCallsearch", "BCENTRYNO", "EntryNo", "", "", "", "", "", "", "", "", "");
                    break;
                 case "RMItem":
                    SW.SWComSearch("BarCodeCallsearch", "BCRMITEM", "RMItem", TxtGrnNo.Text, "", "", "", "", "", "", "", "");
                    break;
                 case "RMLOT":
                    SW.SWComSearch("BarCodeCallsearch", "BCRMLOT", "RMLOT", TxtGrnNo.Text, txtItemcode.Text, "", "", "", "", "", "", "");
                    break;
                 case "PRONo":
                    SW.SWComSearch("BarCodeCallsearch", "BCPRONo", "PRONo", "", "", "", "", "", "", "", "", "");
                    break;
                 case "PItem":
                    SW.SWComSearch("BarCodeCallsearch", "BCPITEM", "PItem", TxtGrnNo.Text, "", "", "", "", "", "", "", "");
                    break;
                 case "PLOT":
                    SW.SWComSearch("BarCodeCallsearch", "BCPLOT", "PLOT", TxtGrnNo.Text, txtItemcode.Text, "", "", "", "", "", "", "");
                    break;


                 case "JobEntryNo":
                    SW.SWComSearch("BarCodeCallsearch", "BCJOBENTRY", "JobEntryNo", "", "", "", "", "", "", "", "", "");
                    break;
                 case "JobItem":
                    SW.SWComSearch("BarCodeCallsearch", "BCJOBITEM", "JobItem", TxtGrnNo.Text, "", "", "", "", "", "", "", "");
                    break;
                 case "JobLot":
                    SW.SWComSearch("BarCodeCallsearch", "BCJOBLOT", "JobLot", TxtGrnNo.Text, txtItemcode.Text, "", "", "", "", "", "", "");
                    break;



                 case "OpenItemEntryNo":
                    SW.SWComSearch("BarCodeCallsearch", "BCOPENITEMENTRY", "OpenItemEntryNo", "", "", "", "", "", "", "", "", "");
                    break;
                 case "OpenItem":
                    SW.SWComSearch("BarCodeCallsearch", "BCOPENITEM", "OpenItem", TxtGrnNo.Text, "", "", "", "", "", "", "", "");
                    break;
                 case "OpenItemLot":
                    SW.SWComSearch("BarCodeCallsearch", "BCOPENITEMLOT", "OpenItemLot", TxtGrnNo.Text, txtItemcode.Text, "", "", "", "", "", "", "");
                    break;


            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "GRNNO":
                    TxtGrnNo.Text = FrmViewNew.listvar;
                    TxtGrnDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    break;

                case "Item":
                    txtItemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "LOT":
                    TxtLot.Text = FrmViewNew.listvar;
                    txtItemQty.Text = FrmViewNew.ListSubVar;
                    break;

                case "EntryNo":
                    TxtGrnNo.Text = FrmViewNew.listvar;
                    TxtGrnDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    break;

                case "RMItem":
                    txtItemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "RMLOT":
                    TxtLot.Text = FrmViewNew.listvar;
                    txtItemQty.Text = FrmViewNew.ListSubVar;
                    break;

                case "PRONo":
                    TxtGrnNo.Text = FrmViewNew.listvar;
                    TxtGrnDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    break;

                case "PItem":
                    txtItemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "PLOT":
                    TxtLot.Text = FrmViewNew.listvar;
                    txtItemQty.Text = FrmViewNew.ListSubVar;
                    break;

                case "JobEntryNo":
                    TxtGrnNo.Text = FrmViewNew.listvar;
                    TxtGrnDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    break;

                case "JobItem":
                    txtItemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "JobLot":
                    TxtLot.Text = FrmViewNew.listvar;
                    txtItemQty.Text = FrmViewNew.ListSubVar;
                    break;


                case "OpenItemEntryNo":
                    TxtGrnNo.Text = FrmViewNew.listvar;
                    TxtGrnDate.Text = Convert.ToDateTime(FrmViewNew.ListSubVar).ToString("dd/MM/yyyy");
                    break;

                case "OpenItem":
                    txtItemcode.Text = FrmViewNew.listvar;
                    txtItemName.Text = FrmViewNew.ListSubVar;
                    break;

                case "OpenItemLot":
                    TxtLot.Text = FrmViewNew.listvar;
                    txtItemQty.Text = FrmViewNew.ListSubVar;
                    break;
            }
        }
        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
               // grpgrn.Visible = false;
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
               
            }
        }

        private void TxtGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbScreen.Text == "SupplierGRN")
                {
                    Callsearch("GRNNO");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "RMConversion")
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "ProductionEntry")
                {
                    Callsearch("PRONo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "ItemOpening")
                {
                    Callsearch("OpenItemEntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "OpenJobCard")
                {
                    Callsearch("JobEntryNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbScreen.Text == "SupplierGRN")
                        {
                            Callsearch("GRNNO");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "RMConversion")
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "ProductionEntry")
                        {
                            Callsearch("PRONo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "ItemOpening")
                        {
                            Callsearch("OpenItemEntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "OpenJobCard")
                        {
                            Callsearch("JobEntryNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbScreen.Text == "SupplierGRN")
                    {
                        Callsearch("GRNNO");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "RMConversion")
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "ProductionEntry")
                    {
                        Callsearch("PRONo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "ItemOpening")
                    {
                        Callsearch("OpenItemEntryNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "OpenJobCard")
                    {
                        Callsearch("JobEntryNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void txtItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbScreen.Text == "SupplierGRN")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "RMConversion")
                {
                    Callsearch("RMItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "ProductionEntry")
                {
                    Callsearch("PItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "ItemOpening")
                {
                    Callsearch("OpenItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "OpenJobCard")
                {
                    Callsearch("JobItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbScreen.Text == "SupplierGRN")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "RMConversion")
                        {
                            Callsearch("RMItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "ProductionEntry")
                        {
                            Callsearch("PItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "ItemOpening")
                        {
                            Callsearch("OpenItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "OpenJobCard")
                        {
                            Callsearch("JobItem");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbScreen.Text == "SupplierGRN")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "RMConversion")
                    {
                        Callsearch("RMItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "ProductionEntry")
                    {
                        Callsearch("PItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "ItemOpening")
                    {
                        Callsearch("OpenItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "OpenJobCard")
                    {
                        Callsearch("JobItem");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLot_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbScreen.Text == "SupplierGRN")
                {
                    Callsearch("LOT");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "RMConversion")
                {
                    Callsearch("RMLOT");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "ProductionEntry")
                {
                    Callsearch("PLOT");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "ItemOpening")
                {
                    Callsearch("OpenItemLot");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
                else if (CmbScreen.Text == "OpenJobCard")
                {
                    Callsearch("JobLot");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLot_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (CmbScreen.Text == "SupplierGRN")
                        {
                            Callsearch("LOT");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "RMConversion")
                        {
                            Callsearch("RMLOT");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "ProductionEntry")
                        {
                            Callsearch("PLOT");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "ItemOpening")
                        {
                            Callsearch("OpenItemLot");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                        else if (CmbScreen.Text == "OpenJobCard")
                        {
                            Callsearch("JobLot");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLot_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (CmbScreen.Text == "SupplierGRN")
                    {
                        Callsearch("LOT");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "RMConversion")
                    {
                        Callsearch("RMLOT");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "ProductionEntry")
                    {
                        Callsearch("PLOT");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "ItemOpening")
                    {
                        Callsearch("OpenItemLot");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                    else if (CmbScreen.Text == "OpenJobCard")
                    {
                        Callsearch("JobLot");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrintBar");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                    if (string.IsNullOrEmpty(TxtGrnNo.Text))
                    {

                        MessageBox.Show( LblGrnNo.Text +" should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtGrnNo.Focus();
                        return;
                    }

                    if (string.IsNullOrEmpty(txtItemcode.Text))
                    {
                        MessageBox.Show("Item Code should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtItemcode.Focus();
                        return;
                    }
                    if (string.IsNullOrEmpty(TxtLot.Text))
                    {
                        MessageBox.Show("LOT No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        TxtLot.Focus();
                        return;
                    }
                    DS.Rows.Clear();
                    if (CmbScreen.Text == "SupplierGRN")
                    {
                        DS = BL.SupGrnSelect("GetBarCode1", TxtGrnNo.Text, TxtLot.Text, "", txtItemcode.Text, "", "", "");
                        if (DS.Rows.Count > 0)
                        {
                            for (int i = 0; i < DS.Rows.Count; i++)
                            {
                                SW.Readinifile();
                                RptOut = new ReportDocument();
                                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                                String reportPath = String.Format("{0}" + "Reports\\Bar1.rpt", PathNew);
                                //string reportPath = String.Format("{0}" + repPath, Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""));
                                //string reportPath = String.Format("{0}" + "bin\\Debug\\Reports\\Bar1.rpt", PathNew);
                                RptOut.Load(reportPath);
                                ConnectionInfo connectionInfo = new ConnectionInfo();
                                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                                connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                                connectionInfo.UserID = SW.ini_USERID.Trim();
                                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                                SetDBLogonForReport(connectionInfo, RptOut);
                                // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                                string data = DS.Rows[i]["BarCode"].ToString();
                                // string data = "GLO0031700005";
                                string strFormula = "({Tbl_SupGrnLot.BarCode} = '" + data.ToString() + "')";
                                //  string strFormula = "({Tbl_ItemMaster.ItemCode} = '" + txtItemcode.Text + "')";
                                //string strFormula = ("({Tbl_SupGrnLot.GrnNo} = ") + data.ToString() + ")";
                                //FrmRptView frmrep1 = new FrmRptView("Reports//Bar1.rpt", strFormula, "all", "", "", 0, "");
                                //  frmrep1.Show();
                                // int Copy = Convert.ToInt32(DS.Tables[0].Rows[i]["AcceptedQty"]);
                                int ncopy = Convert.ToInt32(DS.Rows[i]["LotQty"]);
                                ncopy = 2;
                                //int ncopy = Convert.ToInt32(DtAllocate7.Rows[i]["LotQty"]);
                                //if (Copy > 1)
                                //{
                                //    ncopy = (Copy / 2) + 1;
                                //}
                                //else
                                //{
                                //    ncopy = 1;
                                //}
                                SetDBLogonForReport(connectionInfo, RptOut);
                                RptOut.RecordSelectionFormula = strFormula;
                                for (int j = 0; j < ncopy; j++)
                                {
                                    RptOut.PrintToPrinter(1, true, 0, 0);
                                }
                                RptOut.Close();
                                RptOut.Dispose();
                            }
                        }
                        //DataSet printflag = new DataSet();
                        //          printflag = BL.SupGrnSelect("UpdatePrint", TxtGrnNo.Text, "");
                        //          ErrorResult = BL.checkErrorinDataset(printflag);
                        //          if (ErrorResult == "No Error" || ErrorResult == "No Records")
                        //          {
                        //              //MessageBox.Show("" + ErrorResult + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //              MessageBox.Show("" + "Printed" + "" + " " + "Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //              SW.SWCntrlsClear(this);

                        //          }
                    }
                    else if (CmbScreen.Text == "RMConversion")
                    {
                        DS = BL.SupGrnSelect("GetBarCodeRM", TxtGrnNo.Text, TxtLot.Text, "", txtItemcode.Text, "", "", "");
                        if (DS.Rows.Count > 0)
                        {
                            for (int i = 0; i < DS.Rows.Count; i++)
                            {
                                SW.Readinifile();
                                RptOut = new ReportDocument();
                                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                                String reportPath = String.Format("{0}" + "Reports\\Bar2.rpt", PathNew);
                                RptOut.Load(reportPath);
                                ConnectionInfo connectionInfo = new ConnectionInfo();
                                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                                connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                                connectionInfo.UserID = SW.ini_USERID.Trim();
                                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                                SetDBLogonForReport(connectionInfo, RptOut);
                                // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                                string data = DS.Rows[i]["BarCode"].ToString();
                                string strFormula = "({ShearingProdEntryDt1.BarCode} = '" + data.ToString() + "')";
                                int ncopy = Convert.ToInt32(DS.Rows[i]["Qty"]);
                                ncopy = 2;
                                SetDBLogonForReport(connectionInfo, RptOut);
                                RptOut.RecordSelectionFormula = strFormula;
                                 for (int j = 0; j < ncopy; j++)
                                {
                                    RptOut.PrintToPrinter(1, true, 0, 0);
                                }
                                RptOut.Close();
                                RptOut.Dispose();



                            }
                        }
                    }

                    else if (CmbScreen.Text == "ProductionEntry")
                    {
                        DS = BL.SupGrnSelect("GetBarCodePrdEntry", TxtGrnNo.Text, TxtLot.Text, "", txtItemcode.Text, "", "", "");
                        if (DS.Rows.Count > 0)
                        {
                            for (int i = 0; i < DS.Rows.Count; i++)
                            {
                                SW.Readinifile();
                                RptOut = new ReportDocument();
                                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                                String reportPath = String.Format("{0}" + "Reports\\Bar3.rpt", PathNew);
                                //string reportPath = String.Format("{0}" + repPath, Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""));
                                //string reportPath = String.Format("{0}" + "bin\\Debug\\Reports\\Bar1.rpt", PathNew);
                                RptOut.Load(reportPath);
                                ConnectionInfo connectionInfo = new ConnectionInfo();
                                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                                connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                                connectionInfo.UserID = SW.ini_USERID.Trim();
                                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                                SetDBLogonForReport(connectionInfo, RptOut);
                                // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                                string data = DS.Rows[i]["BarCode"].ToString();
                                string strFormula = "({Tbl_PrdEntBar.BarCode} = '" + data.ToString() + "')";
                                // int Copy = Convert.ToInt32(DS.Tables[0].Rows[i]["AcceptedQty"]);
                                int ncopy = Convert.ToInt32(DS.Rows[0]["Quantity"]);
                                ncopy = 2;
                                SetDBLogonForReport(connectionInfo, RptOut);
                                RptOut.RecordSelectionFormula = strFormula;
                                for (int j = 0; j < ncopy; j++)
                                {
                                    RptOut.PrintToPrinter(1, true, 0, 0);
                                }
                                RptOut.Close();
                                RptOut.Dispose();



                            }
                        }
                    }

                    else if (CmbScreen.Text == "ItemOpening")
                    {
                        DS = BL.SupGrnSelect("GetBarCodeItemStk", TxtGrnNo.Text, TxtLot.Text, "", txtItemcode.Text, "", "", "");
                        if (DS.Rows.Count > 0)
                        {
                            for (int i = 0; i < DS.Rows.Count; i++)
                            {
                                SW.Readinifile();
                                RptOut = new ReportDocument();
                                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                                String reportPath = String.Format("{0}" + "Reports\\Opitemstk.rpt", PathNew);
                                //string reportPath = String.Format("{0}" + repPath, Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""));
                                //string reportPath = String.Format("{0}" + "bin\\Debug\\Reports\\Bar1.rpt", PathNew);
                                RptOut.Load(reportPath);
                                ConnectionInfo connectionInfo = new ConnectionInfo();
                                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                                connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                                connectionInfo.UserID = SW.ini_USERID.Trim();
                                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                                SetDBLogonForReport(connectionInfo, RptOut);
                                // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                                string data = DS.Rows[i]["BarCode"].ToString();
                                string strFormula = "({Tbl_ItemOpenStkLot.BarCode} = '" + data.ToString() + "')";
                                // int Copy = Convert.ToInt32(DS.Tables[0].Rows[i]["AcceptedQty"]);
                                int ncopy = Convert.ToInt32(DS.Rows[0]["LotQty"]);
                                ncopy = 2;
                                SetDBLogonForReport(connectionInfo, RptOut);
                                RptOut.RecordSelectionFormula = strFormula;
                                for (int j = 0; j < ncopy; j++)
                                {
                                    RptOut.PrintToPrinter(1, true, 0, 0);
                                }
                                RptOut.Close();
                                RptOut.Dispose();



                            }
                        }
                    }
                    else if (CmbScreen.Text == "OpenJobCard")
                    {
                        DS = BL.SupGrnSelect("GetBarCodeOpenJob", TxtGrnNo.Text, TxtLot.Text, "", txtItemcode.Text, "", "", "");
                        if (DS.Rows.Count > 0)
                        {
                            for (int i = 0; i < DS.Rows.Count; i++)
                            {
                                SW.Readinifile();
                                RptOut = new ReportDocument();
                                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                                String reportPath = String.Format("{0}" + "Reports\\OpJobBarcode.rpt", PathNew);
                                //string reportPath = String.Format("{0}" + repPath, Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""));
                                //string reportPath = String.Format("{0}" + "bin\\Debug\\Reports\\Bar1.rpt", PathNew);
                                RptOut.Load(reportPath);
                                ConnectionInfo connectionInfo = new ConnectionInfo();
                                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                                connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                                connectionInfo.UserID = SW.ini_USERID.Trim();
                                connectionInfo.Password = SW.ini_PASSWORD.Trim();
                                SetDBLogonForReport(connectionInfo, RptOut);
                                // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                                string data = DS.Rows[i]["BarCode"].ToString();
                                string strFormula = "({Tbl_OpenJobCardLot.BarCode} = '" + data.ToString() + "')";
                                // int Copy = Convert.ToInt32(DS.Tables[0].Rows[i]["AcceptedQty"]);
                                int ncopy = Convert.ToInt32(DS.Rows[0]["BinQty"]);
                                ncopy = 2;
                                SetDBLogonForReport(connectionInfo, RptOut);
                                RptOut.RecordSelectionFormula = strFormula;
                                for (int j = 0; j < ncopy; j++)
                                {
                                    RptOut.PrintToPrinter(1, true, 0, 0);
                                }
                                RptOut.Close();
                                RptOut.Dispose();



                            }
                        }
                    }

                    MessageBox.Show("" + "Printed" + "" + " " + "Successfully", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                     SW.SWCntrlsClear(this);

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                RptOut.Close();
                RptOut.Dispose();
            }
        }

        private void CmbScreen_SelectedIndexChanged(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            if (CmbScreen.Text == "SupplierGRN")
            {
                grpgrn.Visible = true;
                LblGrnNo.Text = "GRN No :";
                LblGrnDate.Text = "GRN Date :";
            }
            else if (CmbScreen.Text == "RMConversion" || CmbScreen.Text == "ItemOpening" || CmbScreen.Text == "OpenJobCard")
            {
                grpgrn.Visible = true;
                LblGrnNo.Text = "Entry No :";
                LblGrnDate.Text = "Entry Date :";
            }
            else if (CmbScreen.Text == "ProductionEntry")
            {
                grpgrn.Visible = true;
                LblGrnNo.Text = "PRD No :";
                LblGrnDate.Text = "PRD Date :";
            }
            else
            {
                grpgrn.Visible = false;
            }

        }
    }
}
