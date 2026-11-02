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
using System.Text.RegularExpressions;

namespace SWOT_MFG
{
    public partial class FrmRejectionNewAnalysis : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        public FrmRejectionNewAnalysis()
        {
            InitializeComponent();
        }

        private void FrmRejectionAnalysis_Load(object sender, EventArgs e)
        {
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            } 
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            FlexProcess.DataSource = null;
            FlexProcess.Rows = 1;
            DTP1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            DTP2.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(DTP2.Text).ToString("MM/dd/yyyy")) == false)
            {
                DTP2.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            } 
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xlsx)|*.xlsx";
            sfd.FileName = "Rejection Analysis" + " " + DTP1.Text.Replace(@"/", "-") + "," + DTP2.Text.Replace(@"/", "-");
            Regex pattern = new Regex("[;,\t\r ]|[\n]{2}");
            pattern.Replace(DTP1.Text, "\n");
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                FlexProcess.SaveExcel(sfd.FileName,FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = FlexProcess.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            FlexProcess.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (txtloccode.Text != "")
                {
                    FlexProcess.DataSource = null;
                    DataTable dt = new DataTable();
                    if (ChkRework.Checked == false)
                    {
                        dt = BL.SelectRejectionNewAnalysis(DTP1.Text, DTP2.Text, "Process", txtloccode.Text, TxtItemCode.Text, CmbType.Text, TxtInspNo.Text);
                    }
                    else
                    {
                        dt = BL.SelectRejectionNewAnalysis(DTP1.Text, DTP2.Text, "ReworkProcess", txtloccode.Text, TxtItemCode.Text, CmbType.Text, TxtInspNo.Text);
                    }
                    if (dt.Rows.Count > 0)
                    {
                        FlexProcess.DataSource = dt;
                        FlexProcess.AutoSizeCols();
                        FlexProcess.AllowMerging = AllowMergingEnum.Free;
                        FlexProcess.AllowMerging = AllowMergingEnum.Free;

                    }
                    else
                    {
                        MessageBox.Show("No Records Found", SW.strCompanyName);
                    }
                    FlexProcess.AllowMerging = AllowMergingEnum.Free;
                    //FlexProcess.AllowMerging = AllowMergingEnum.RestrictRows;
                }
                else
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName);
                    txtloccode.Focus();
                    return;
                }
            }
            else
            {
                MessageBox.Show("Please Select Type");
            }
          
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (ChkRework.Checked == false)
                    {
                        switch (_strOpt)
                        {

                            case "ItemCode":
                                SW.SWComSearch("RejectionSummaryAnalysisCallsearch", "ItemCode", "ItemCode", DTP1.Text, DTP2.Text, txtloccode.Text, CmbType.Text, TxtInspNo.Text, "", "", "", "");
                                break;
                            case "Location":
                                SW.SWComSearch("RejectionSummaryAnalysisCallsearch", "Location", "Location", DTP1.Text, DTP2.Text, txtloccode.Text, CmbType.Text, TxtInspNo.Text, "", "", "", "");
                                break;
                            case "InspNo":
                                SW.SWComSearch("RejectionSummaryAnalysisCallsearch", "InspNo", "InspNo", DTP1.Text, DTP2.Text, txtloccode.Text, CmbType.Text, TxtItemCode.Text, "", "", "", "");
                                break;
                        }
                    }
                    else
                    {
                        switch (_strOpt)
                        {

                            case "ItemCode":
                                SW.SWComSearch("RejectionSummaryAnalysisCallsearch", "ReworkItemCode", "ItemCode", DTP1.Text, DTP2.Text, txtloccode.Text, CmbType.Text, TxtInspNo.Text, "", "", "", "");
                                break;
                            case "Location":
                                SW.SWComSearch("RejectionSummaryAnalysisCallsearch", "ReworkLocation", "Location", DTP1.Text, DTP2.Text, txtloccode.Text, CmbType.Text, TxtInspNo.Text, "", "", "", "");
                                break;
                            case "InspNo":
                                SW.SWComSearch("RejectionSummaryAnalysisCallsearch", "ReworkInspNo", "InspNo", DTP1.Text, DTP2.Text, txtloccode.Text, CmbType.Text, TxtItemCode.Text, "", "", "", "");
                                break;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please Select Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "ItemCode":
                        TxtItemCode.Text = FrmViewNew.listvar;
                        TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Location":
                        txtloccode.Text = FrmViewNew.listvar;
                        TxtLocName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "InspNo":
                        TxtInspNo.Text = FrmViewNew.listvar;
                        //TxtItemName.Text = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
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
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;

                }
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    Callsearch("ItemCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
                    FrmV.ShowDialog(this);

                }
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ItemCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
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
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtLocName_Enter(object sender, EventArgs e)
        {
            label5.Visible = true;
        }

        private void TxtLocName_Leave(object sender, EventArgs e)
        {
            label5.Visible = false;
        }

        private void TxtItemName_Enter(object sender, EventArgs e)
        {
            label4.Visible = true;
        }

        private void TxtItemName_Leave(object sender, EventArgs e)
        {
            label4.Visible = false;
        }

        private void DTP1_Leave(object sender, EventArgs e)
        {
            try
            {
                if (DTP1.Text != "")
                {
                    if (DTP1.Text.Length < 10)
                    {
                        SW.IsDate(DTP1.Text);
                        DTP1.Focus();
                    }
                    else
                    {
                        if (DTP2.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DTP2.Text), Convert.ToDateTime(DTP1.Text), "To Date") == false)
                            {
                                DTP1.Text = "";
                                DTP1.Focus();
                            }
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

        private void DTP2_Leave(object sender, EventArgs e)
        {
            try
            {
                if (DTP1.Text != "")
                {
                    if (DTP1.Text.Length < 10)
                    {
                        SW.IsDate(DTP1.Text);
                        DTP1.Focus();
                    }
                    else
                    {
                        if (DTP2.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(DTP2.Text), Convert.ToDateTime(DTP1.Text), "To Date") == false)
                            {
                                DTP1.Text = "";
                                DTP1.Focus();
                            }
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

        private void TxtInspNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
                    FrmV.ShowDialog(this);

                }
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtInspNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("InspNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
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
                else
                {
                    MessageBox.Show("Please Select Type");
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

        private void TxtInspNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbType.Text != "")
                {

                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "RejetionNewAnalysis");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                    e.Handled = true;

                }
                else
                {
                    MessageBox.Show("Please Select Type");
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
       
    }
}
