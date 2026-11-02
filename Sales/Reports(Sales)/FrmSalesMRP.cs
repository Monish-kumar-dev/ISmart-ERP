using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Windows.Forms.DataVisualization.Charting;
using System.Globalization;

namespace SWOT_MFG
{
    public partial class FrmSalesMRP : Form
    {
        string CurrentData = "";
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String HeadSchMonth = "", HeadGroupCode="", HeadCustomerCode = "", HeadPartCode = "";
        string OTIF = "", ASNQTY = "", ASNVAlue = "", SchQtyPer = "", SchValue = "";
        string OTIF1 = "", ASNQTY1 = "", ASNVAlue1 = "", SchQtyPer1 = "", SchValue1 = "";

        public FrmSalesMRP()
        {
            InitializeComponent();
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("Marketcallsearch1", "INVOICEOVERALLSUMMARYLOCATION", "Location", MdlAuto.StrAccYear,txtcust.Text,txtPartName.Text, TxtScheduleMonth.Text,"","", "", "", "");
                        break;

                    case "CustCode":
                        if (TxtLocationName.Text != "")
                        {
                            SW.SWComSearch("Marketcallsearch1", "INVOICEOVERALLCUSTCODE", "CustCode", MdlAuto.StrAccYear, TxtLocationCode.Text,txtPartName.Text, TxtScheduleMonth.Text, "","", "", "", "");
                        }
                            break;
                    case "PartCode":
                            if (TxtLocationName.Text!="")
                            {
                                SW.SWComSearch("Marketcallsearch1", "INVOICEOVERALLPARTCODE", "PartCode",MdlAuto.StrAccYear, TxtLocationCode.Text , txtcust.Text, TxtScheduleMonth.Text,"","", "", "", "");
                            }
                                break;
                    case "ScheduleMonth":
                                if (TxtLocationName.Text != "")
                                {
                                    SW.SWComSearch("Marketcallsearch1", "INVOICEOVERALBUSSINESS", "ScheduleMonth",MdlAuto.StrAccYear, TxtLocationCode.Text , txtcust.Text,txtPartName.Text, "","", "", "", "");
                                 }
                                    break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    break;

                case "CustCode":
                    TxtCustCode.Text = FrmViewNew.ListSubVar;
                    txtcust.Text = FrmViewNew.listvar;
                    break;

                case "PartCode":
                    TxtPartCode.Text = FrmViewNew.ListSubVar;
                    txtPartName.Text = FrmViewNew.listvar;
                    break;

                case "ScheduleMonth":
                    TxtScheduleMonth.Text = FrmViewNew.listvar;
                    break;

            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            CmbType.Text = "Summary";
            if (TxtLocationCode.Text != "")
            {
                
                string RepType="";
                if (CmbType.Text == "Summary" || CmbType.Text == "Schedule MIS Report"  )
                {
                    if (CmbType.Text == "Summary")
                    {
                        RepType = "Summary";
                    }
                    else if (CmbType.Text == "Schedule MIS Report")
                    {
                        RepType = "Schedule MIS Report";
                    }
                    
                       
                    
                    LblItem.Visible = true;
                    label4.Visible = true;
                    TxtCustCode.Visible = true;
                    TxtPartCode.Visible = true;

                }
                else if (CmbType.Text == "Plan Vs Invoice")
                {
                    if (TxtScheduleMonth.Text == "")
                    {
                        MessageBox.Show("Month Name should not be empty", SW.strCompanyName);
                        return;
                    }

                    RepType = "Plan Vs Invoice";
                    LblItem.Visible = true;
                 
                    label4.Visible = true;
                    TxtCustCode.Visible = true;
                  
                    TxtPartCode.Visible = true;
                }
                else if (CmbType.Text == "Schedule  Vs Invoice")
                {
                    if (TxtScheduleMonth.Text == "")
                    {
                        MessageBox.Show("Month Name should not be empty", SW.strCompanyName);
                        return;
                    }


                    RepType = "Schedule  Vs Invoice";
                    LblItem.Visible = false;
               
                    label4.Visible = false;
                    TxtCustCode.Visible = false;
                   
                    TxtPartCode.Visible = false;
                }
                else if (CmbType.Text == "Delivery Performance")
                {
                    HeadGroupCode = "";
                    RepType = "Delivery Performance";
                    LblItem.Visible = true;
                   
                    label4.Visible = true;
                    TxtCustCode.Visible = true;
                  
                    TxtPartCode.Visible = true;
                }
                if (CmbType.Text == "Delivery Performance")
                {
                    CurrentData = "GROUP";
                    //CurrentData = "Month";
                }
                else
                {
                    CurrentData = "Bussiness";
                }
                HeadSchMonth =  HeadCustomerCode =  HeadPartCode = "";
                Process(RepType, CurrentData);

            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void Process(string RepType,string Level)
        {
            DataTable Data = new DataTable();
            this.GrdSummary.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
            if (RepType != "")
            {
                if (HeadSchMonth == "")
                {
                    HeadSchMonth = TxtScheduleMonth.Text;
                }

                if (HeadCustomerCode == "")
                {
                    HeadCustomerCode = txtcust.Text;
                }

                if (TxtScheduleMonth.Text != "")
                {
                    HeadSchMonth = TxtScheduleMonth.Text;
                }

                if (txtcust.Text != "")
                {
                    HeadCustomerCode = txtcust.Text;
                }

                if (txtPartName.Text != "")
                {
                    HeadPartCode = txtPartName.Text;
                }
                Data = BL.SelectSalesSummary(TxtLocationCode.Text, HeadSchMonth, HeadPartCode, HeadCustomerCode, RepType, MdlAuto.StrAccYear, Level);
                    if (Data.Rows.Count > 0)
                    {
                        GrdSummary.Rows.Fixed = 1;
                        GrdSummary.DataSource = Data;
                        C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                        cc1.BackColor = Color.Pink;
                        cc1.Font = new Font("Arial", 10, FontStyle.Bold);
                        this.GrdSummary.Rows[GrdSummary.Rows.Count - 1].Style = this.GrdSummary.Styles["ColumnColor1"];
                        SW.SWRowHeaderNoComp(GrdSummary);
                        GrdSummary.AutoSizeCols();
                    }
                    else
                    {
                        GrdSummary.DataSource = null;
                    }
               
            }
            else
            {
                MessageBox.Show("Type should not be empty", SW.strCompanyName);
                return;
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtPartCode.Clear();
            TxtCustCode.Clear();
            txtcust.Clear();
            TxtScheduleMonth.Clear();
            HeadSchMonth = "";
            HeadCustomerCode = "";
            HeadPartCode = "";
            GrdSummary.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            CmbType.Text = "Summary";
        }

        private void button2_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void FrmScheduleSummary_Load(object sender, EventArgs e)
        {
            CmbType.Text = "Summary";
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
            FrmV.Show(this);
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtScheduleNo_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("CustCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    txtcust.Clear();
                    TxtCustCode.Clear();
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtWorkOrderNo_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("WoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtWorkOrderNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("WoNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtWorkOrderNo_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("PartCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Back)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                else if (e.KeyChar == (int)Keys.Back)
                {
                    TxtPartCode.Clear();
                    txtPartName.Clear();
                }

            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleMonth_DoubleClick(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                Callsearch("ScheduleMonth");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                FrmV.Show(this);
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleMonth_KeyDown(object sender, KeyEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScheduleMonth");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        private void TxtScheduleMonth_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ScheduleMonth");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "OverAllInvoiceSummaryReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("Location Code should not be empty", SW.strCompanyName);
            }
        }

        

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            HeadSchMonth = "";
            HeadCustomerCode = "";
            HeadPartCode = "";
            if (CmbType.Text == "Summary")
            {
                TxtCustCode.Visible = true;
                TxtPartCode.Visible = true;
                LblItem.Visible = true;
                label4.Visible = true;

            }
            else if (CmbType.Text == "Schedule  Vs Invoice")
            {
                TxtCustCode.Visible = false;
             
                TxtPartCode.Visible = false;
                LblItem.Visible = false;
             
                label4.Visible = false;
            }
            else if (CmbType.Text == "Delivery Performance")
            {
                LblItem.Visible = true;
             
                label4.Visible = true;
                TxtCustCode.Visible = true;
              
                TxtPartCode.Visible = true;
            }
            else if (CmbType.Text == "Plan Vs Invoice")
            {
                            
                LblItem.Visible = true;
               
                label4.Visible = true;
                TxtCustCode.Visible = true;
             
                TxtPartCode.Visible = true;
            }
        }

        private void GrdSummary_KeyDown(object sender, KeyEventArgs e)
        
        {
            if (GrdSummary.RowSel > 0)
            {
                if (CmbType.Text == "Summary")
                {
                    int Row = GrdSummary.RowSel;
                    if ((int)e.KeyCode == (int)Keys.Enter)
                    {
                        if (CurrentData == "Bussiness")
                        {
                            CurrentData = "Customer";
                            HeadSchMonth = Convert.ToString(GrdSummary[Row, 1]);
                            Process(CmbType.Text, CurrentData);
                        }
                        else if (CurrentData == "Customer")
                        {
                            CurrentData = "Item";
                            HeadSchMonth = Convert.ToString(GrdSummary[Row, 1]);
                            HeadCustomerCode = Convert.ToString(GrdSummary[Row, 3]);
                            Process(CmbType.Text, CurrentData);
                        }
                    }
                    else if ((int)e.KeyCode == (int)Keys.Back)
                    {
                        if (CurrentData == "Customer")
                        {
                            CurrentData = "Bussiness";
                            HeadSchMonth = "";
                            HeadCustomerCode = "";
                            Process(CmbType.Text, CurrentData);
                        }
                        else if (CurrentData == "Item")
                        {
                            CurrentData = "Customer";
                            HeadSchMonth = "";
                            Process(CmbType.Text, CurrentData);
                        }
                    }
                }
             
            }
        }
        public void SWRowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 1; y < GV.Rows.Count - 1; y++)
                {
                    GV[y + 1, 0] = "" + Convert.ToString(y) + "";
                }
            }
        }

        private void CmbType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
    }
}
