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


namespace SWOT_MFG
{
    public partial class FrmPlanSummaryReport : Form
    {
        string CurrentData = "";
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        public FrmPlanSummaryReport()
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
                        SW.SWComSearch("PLanReportcallsearch", "CNLOCATION", "Location", MdlAuto.StrUserName, MdlAuto.StrAccYear, "", "", "", "", "", "", "");
                        break;

                    case "PlanNo":
                        SW.SWComSearch("PLanReportcallsearch", "CPLANNO", "PlanNo", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtProdCode.Text, TxtCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "");
                        break;

                    case "CustCode":

                        SW.SWComSearch("PLanReportcallsearch", "CPLANCUSTCODE", "CustCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtProdCode.Text, TxtFrom.Text, TxtTo.Text, TxtPlanNo.Text, "", "", "");    
                        break;

                    case "PartCode":

                        SW.SWComSearch("PLanReportcallsearch", "CPLANPARTCODE", "PartCode", TxtLocationCode.Text, MdlAuto.StrAccYear, TxtPlanNo.Text,TxtFrom.Text, TxtTo.Text, TxtCustCode.Text, "", "", "");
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

                case "PlanNo":
                    TxtPlanNo.Text = FrmViewNew.listvar;
                    break;

                case "CustCode":
                    TxtCustCode.Text = FrmViewNew.listvar ;
                    TxtCustName.Text = FrmViewNew.ListSubVar;
                    break;

                case "PartCode":
                    TxtProdCode.Text = FrmViewNew.listvar;
                    TxtProdName.Text = FrmViewNew.ListSubVar; 
                    break;

            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtProdCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PartCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProdCode_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtProdCode_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PlanNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PlanNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PlanNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPlanNo_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtPlanNo_Leave(object sender, EventArgs e)
        {
            label7.Visible = false;
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("CustCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CustCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PlanRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtCustCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
              LoadReport();
                     
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        public void LoadReport()
        {
            DataTable Data = new DataTable();
            Data = BL.SelectPlanRptNew(TxtLocationCode.Text, TxtPlanNo.Text, TxtProdCode.Text, TxtCustCode.Text, TxtFrom.Text, TxtTo.Text,"btnProcess", MdlAuto.StrAccYear);
            if (Data.Rows.Count > 0)
            {

                 GrdSummary.Rows.Count = 1;
                GrdSummary.Rows.Fixed = 1;
                GrdSummary.Cols.Count = 12;
                GrdSummary[0, 0] = "SL NO";
                GrdSummary[0, 1] = "Despatch Plan No";
                GrdSummary[0, 2] = "Despatch Plan Dt";
                GrdSummary[0, 3] = "Customer Code";
                GrdSummary[0, 4] = "Customer Name";
                GrdSummary[0, 5] = "Part No";
                GrdSummary[0, 6] = "Customer Part No";
                GrdSummary[0, 7] = "Part Name";
                GrdSummary[0, 8] = "Plan Quantity";
                GrdSummary[0, 9] = "Finished Quantity";
                GrdSummary[0, 10] = "Invoice Quantity";
                GrdSummary[0, 11] = "Delivery Performance";

                for (int i = 0; i < Data.Rows.Count; i++)
                {
                    GrdSummary.Rows.Add();
                    GrdSummary[i + 1, 1] = Data.Rows[i]["PlanNo"];
                    GrdSummary[i + 1, 2] = Data.Rows[i]["PlanDate"];
                    GrdSummary[i + 1, 3] = Data.Rows[i]["CustomerCode"];
                    GrdSummary[i + 1, 4] = Data.Rows[i]["CustomerName"];
                    GrdSummary[i + 1, 5] = Data.Rows[i]["Itemcode"];
                    GrdSummary[i + 1, 6] = Data.Rows[i]["CustomerPartNo"];
                    GrdSummary[i + 1, 7] = Data.Rows[i]["ItemName"];
                    GrdSummary[i + 1, 8] = Data.Rows[i]["PlanQuantity"];
                    GrdSummary[i + 1, 9] = Data.Rows[i]["FinishedQuantity"];
                    GrdSummary[i + 1, 10] = Data.Rows[i]["InvoiceQty"];
                    GrdSummary[i + 1, 11] = Data.Rows[i]["DeliveryPerformance"];
                }
              
                //GrdSummary.Rows.Fixed = 1;
                //GrdSummary.DataSource = Data;

                SW.SWRowHeaderNoComp(GrdSummary);
                GrdSummary.AutoSizeCols();
                GrdSummary.AllowMerging = AllowMergingEnum.Free;
            }
            else
            {
                GrdSummary.DataSource = null;
            }
        }
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            GrdSummary.DataSource = null;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCustCode.Clear();
            TxtCustName.Clear();
            TxtProdCode.Clear();
            TxtProdName.Clear();
            TxtPlanNo.Clear();

        
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
           
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
           
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdSummary.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdSummary.PrintGrid("DespatchPlan",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(TxtFrom.Text) < Convert.ToDateTime(("01/04/" + MdlAuto.StrAccYear.Substring(0, 4))) || Convert.ToDateTime(TxtFrom.Text) > Convert.ToDateTime(("31/03/" + MdlAuto.StrAccYear.Substring(5, 4))))
            {
                TxtFrom.Text = "";
                MessageBox.Show("Date Should be with the Current Accounting Year", SW.strCompanyName);
            }
        }

        private void FrmPlanSummaryReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdSummary);
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
          
        }

   

       
    }
}
