using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class SCInspRatingReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
       
        public SCInspRatingReport()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            ScRating();
        }

    
        public void ScRating()
        {
            try
            {
                GrdScInspRatingReport.Cols.Count = 17;
                GrdScInspRatingReport.Rows.Count = 1;
                DataSet DS = new DataSet();

                DS = BL.SelectScInspRatingreport("ScRating", TxtLocationCode.Text, TxtCode.Text, "",TxtFrom.Text,TxtToDate.Text);
                if (DS.Tables[0].Rows.Count > 0)
                {
                    GrdScInspRatingReport.Tree.Style = TreeStyleFlags.None;
                    GrdScInspRatingReport.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdScInspRatingReport.AllowDragging = AllowDraggingEnum.Both;
                    GrdScInspRatingReport.AllowFreezing = AllowFreezingEnum.Both;
                    GrdScInspRatingReport[0, 0] = "SI No";
                    GrdScInspRatingReport[0, 1] = "Supplier Name";
                    GrdScInspRatingReport[0, 2] = "No Of Lot Accepted";
                    GrdScInspRatingReport[0, 3] = "No Of Lot Cond. Accecpted";
                    GrdScInspRatingReport[0, 4] = " No Of  Lot Rejected";
                    GrdScInspRatingReport[0, 5] = "Total No Of  LOT";
                    GrdScInspRatingReport[0, 6] = "Customer Issue (yes=0 No=35)";
                    GrdScInspRatingReport[0, 7] = "Premium Freight (yes=0  No=10)";
                    GrdScInspRatingReport[0, 8] = "Total No Of Qty Received";
                    GrdScInspRatingReport[0, 9] = "Total No of Qty Accepted";
                    GrdScInspRatingReport[0, 10] = "Total No of Qty Rejected";
                    GrdScInspRatingReport[0, 11] = "Customer Rejection Qty";
                    GrdScInspRatingReport[0, 12] = "Overall Qty Rejected";
                    GrdScInspRatingReport[0, 13] =  "PPM";
                    GrdScInspRatingReport[0, 14] = "QUALITY RATING (%)";
                    GrdScInspRatingReport[0, 15] = "DELIVERY RATING (%)";
                    GrdScInspRatingReport[0, 16] = "OVERALL RATING (%)";
             

                    GrdScInspRatingReport.Cols[0].Width = 50;
                    GrdScInspRatingReport.Cols[1].Width = 200;
                    GrdScInspRatingReport.Cols[2].Width = 200;
                    GrdScInspRatingReport.Cols[3].Width = 200;
                    GrdScInspRatingReport.Cols[4].Width = 200;
                    GrdScInspRatingReport.Cols[5].Width = 200;
                    GrdScInspRatingReport.Cols[6].Width = 200;
                    GrdScInspRatingReport.Cols[7].Width = 200;
                    GrdScInspRatingReport.Cols[8].Width = 200;
                    GrdScInspRatingReport.Cols[9].Width = 200;
                    GrdScInspRatingReport.Cols[10].Width = 200;
                    GrdScInspRatingReport.Cols[11].Width = 200;
                    GrdScInspRatingReport.Cols[12].Width = 200;
                    GrdScInspRatingReport.Cols[13].Width = 200;
                    GrdScInspRatingReport.Cols[14].Width = 200;
                    GrdScInspRatingReport.Cols[15].Width = 250;

                    int j = 0;
                    for (int i = 1; i <= DS.Tables[0].Rows.Count; i++)
                    {
                        GrdScInspRatingReport.Rows.Add();
                        GrdScInspRatingReport[i, 1] = DS.Tables[0].Rows[j]["SupplierName"].ToString();
                        GrdScInspRatingReport[i, 2] = DS.Tables[0].Rows[j]["nooflotacc"].ToString();
                        GrdScInspRatingReport[i, 3] = DS.Tables[0].Rows[j]["nooflotcond"].ToString();
                        GrdScInspRatingReport[i, 4] = DS.Tables[0].Rows[j]["nolotrej"].ToString();
                        GrdScInspRatingReport[i, 5] = DS.Tables[0].Rows[j]["TotNOfLot"].ToString();
                        GrdScInspRatingReport[i, 6] = DS.Tables[0].Rows[j]["custissno"].ToString();
                        GrdScInspRatingReport[i, 7] = DS.Tables[0].Rows[j]["Premiumiss"].ToString();
                        GrdScInspRatingReport[i, 8] = DS.Tables[0].Rows[j]["TotNoQtyrec"].ToString();
                        GrdScInspRatingReport[i, 9] = DS.Tables[0].Rows[j]["TotNoQtySAcc"].ToString();
                        GrdScInspRatingReport[i, 10] = DS.Tables[0].Rows[j]["TotNoQtyRej"].ToString();
                        GrdScInspRatingReport[i, 11] = DS.Tables[0].Rows[j]["custrejqty"].ToString();
                        GrdScInspRatingReport[i, 12] = DS.Tables[0].Rows[j]["OverAllRej"].ToString();
                        String TotNoOfQtyRec, nooflotacc, nooflotcond,Deliveryrating,CustomerIssNo = "0.00";
                        String OverAllRej,OverallRating = "0.00";
                        String nolotrej= "0.00";
                        String TotNOfLot ="0.00";
                        Double TotNoOfQtyRecD  = 0;
                        Double TotNOfLotD = 0;
                        Double OverAllRejD = 0;
                        Double nooflotaccD = 0;
                        Double nooflotcondD, nolotrejD = 0;
                        Double PPM, nooflotaccDD, QR1, QR2, QR3 = 0;
                        Double QualityRating = 0;
                        Double  CustomerIssNoN = 0;
                        Double DeliveryratingD = 0;
                        Double OverallRatingR,ORATEL = 0;
                        TotNoOfQtyRec = DS.Tables[0].Rows[j]["TotNoQtyrec"].ToString();
                        OverAllRej = DS.Tables[0].Rows[j]["OverAllRej"].ToString();
                        nooflotacc = DS.Tables[0].Rows[j]["nooflotacc"].ToString();
                        nooflotcond = DS.Tables[0].Rows[j]["nooflotcond"].ToString();
                        TotNOfLot = DS.Tables[0].Rows[j]["TotNOfLot"].ToString();
                        CustomerIssNo = DS.Tables[0].Rows[j]["custissno"].ToString();
                        if (!String.IsNullOrEmpty(TotNoOfQtyRec))
                        {
                            TotNoOfQtyRecD = Convert.ToDouble(TotNoOfQtyRec);
                        }
                        else
                        {
                            TotNoOfQtyRecD = 0;
                        }
                        if (!String.IsNullOrEmpty(CustomerIssNo))
                        {
                            CustomerIssNoN = Convert.ToDouble(CustomerIssNo);
                        }
                        else
                        {
                            CustomerIssNoN = 0;
                        }
                        if (!String.IsNullOrEmpty(OverAllRej))
                        {
                            OverAllRejD = Convert.ToDouble(OverAllRej);
                        }
                        else
                        {
                            OverAllRejD = 0;
                        }
                        PPM = (Convert.ToDouble(OverAllRejD) / Convert.ToDouble(TotNoOfQtyRec)) * 1000000;
                        GrdScInspRatingReport[i, 13] = PPM.ToString("F2");
                        if (!String.IsNullOrEmpty(nooflotacc))
                        {
                            nooflotaccD = Convert.ToDouble(nooflotacc);
                        }
                        else
                        {
                            nooflotaccD = 0;
                        }

                        if (!String.IsNullOrEmpty(nooflotcond))
                        {
                            nooflotcondD = Convert.ToDouble(nooflotcond);
                        }
                        else
                        {
                            nooflotcondD = 0;
                        }
                        if (!String.IsNullOrEmpty(nolotrej))
                        {
                            nolotrejD = Convert.ToDouble(nolotrej);
                        }
                        else
                        {
                            nolotrejD = 0;
                        }
                        if (!String.IsNullOrEmpty(TotNOfLot))
                        {
                            TotNOfLotD = Convert.ToDouble(TotNOfLot);
                        }
                        else
                        {
                            TotNOfLotD = 0;
                        }
                        Deliveryrating = DS.Tables[0].Rows[j]["DR"].ToString();
                        if (!String.IsNullOrEmpty(Deliveryrating))
                        {
                            DeliveryratingD = Convert.ToDouble(Deliveryrating);
                        }
                        else
                        {
                            DeliveryratingD = 0;
                        }
                        QualityRating = (Convert.ToDouble(nooflotaccD * 1) + (nooflotcondD * 0.3) + (nolotrejD * 0));
                        //QR1 = (TotNOfLotD * 65 + CustomerIssNoN);
                        QR1 = (TotNOfLotD);
                        QR2 = ((QualityRating) / QR1);
                        QR3 = (QR2) * 65 + CustomerIssNoN;
                        GrdScInspRatingReport[i, 14] = QR3.ToString("F2");
                        GrdScInspRatingReport[i, 15] = DeliveryratingD;
                        OverallRatingR = (DeliveryratingD) + (QR3);
                        ORATEL = (OverallRatingR / 2);
                        GrdScInspRatingReport[i, 16] = ORATEL;
                        j++;
  
                    }
                    SW.SWRowHeaderNocomp(GrdScInspRatingReport);
                    GrdScInspRatingReport.AutoSizeCols();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            GrdScInspRatingReport.Rows.Count = 1;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtCode.Clear();
            TxtName.Clear();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {

                GrdScInspRatingReport.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);

            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdScInspRatingReport.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdScInspRatingReport.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

 
        public void Callsearch(string _strOpt)
        {
            switch (_strOpt)
            {
                 case "Location":
                    string str = "select distinct a.LocationCode,b.LocationName from VIWSCRATING a,Tbl_Location b where a.LocationCode=b.LocationCode ";
                    if (TxtCode.Text != "")
                    {
                        str = str + " " + "and" + " " + "a.SupplierCode=" + "'" + TxtCode.Text + "'";
                    }
                    SW.SWComSearch(str, "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                    case "Code":
                    string str1 = "Select  Distinct a.SupplierCode,a.SupplierName from VIWSCRATING A ,Tbl_Location b Where a.LocationCode=b.LocationCode ";

                    if (TxtLocationCode.Text != "")
                    {
                        str1 = str1 + " " + "and" + " " + "a.LocationCode=" + "'" + TxtLocationCode.Text + "'";
                    }
                    SW.SWComSearch(str1, "Code", "a.SupplierCode", "a.SupplierName", this, "where", "Subcontractor Code", "Subcontractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
        
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            
            Callsearch("Location");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRatingReport");
            FrmV.Show(this);
            
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        { 
            
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRatingReport");
                FrmV.Show(this);

            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
            
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {  
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRatingReport");
                FrmV.Show(this);
                e.Handled = true;

            }
            e.Handled = true;
             
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHp.Visible = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {

            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":                    
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    break;
                    case "Code":
                    TxtCode.Text = FrmView.listvar;
                    TxtName.Text = FrmView.ListSubVar;
                    break;
            }
        }

        private void TxtCode_DoubleClick(object sender, EventArgs e)
        {
            
                Callsearch("Code");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRatingReport");
                FrmV.Show(this);
            
        }

        private void TxtCode_KeyDown(object sender, KeyEventArgs e)
        { 
               int keyCode = (int)Keys.F1;
               if ((int)e.KeyCode == keyCode)
               {
                   Callsearch("Code");
                   SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRatingReport");
                   FrmV.Show(this);

               }
               else
               {
                   e.SuppressKeyPress = false;
                   e.Handled = true;
               }
        }

        private void TxtCode_KeyPress(object sender, KeyPressEventArgs e)
        {  
            
             
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Code");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ScInspRatingReport");
                    FrmV.Show(this);
                    e.Handled = true;

                }
             
        }

        private void SCInspRatingReport_Load(object sender, EventArgs e)
        {

            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtToDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            GrdScInspRatingReport.AllowEditing = false;
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker2_Validating(object sender, CancelEventArgs e)
        {

        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtToDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
        }
    }
}
