using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;

namespace SWOT_MFG
{
    public partial class FrmDispatchReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();

        public FrmDispatchReport()
        {
            InitializeComponent();
        }

        private void FrmDispatchReport_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdDispatchRpt);
           //GrdDispatchRpt.Rows.Count = 2;
           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);              
           }
          
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct  a.LocationCode,b.LocationName  from Tbl_InvoiceHd a,Tbl_Location  b where a.LocationCode =b.LocationCode and InvoiceType='Taxable' and accyear ='" + MdlAuto.StrAccYear + "'", "Location", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;                  
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                         dt.Rows.Clear();
                         GrdDispatchRpt.Rows.Count = 1;
                         ChkAll.Checked = false;
                         for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmDispatchReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmDispatchReport_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                 
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                else if (e.KeyChar == 39)
                {
                    e.Handled = true;
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }      

        private void BtnExport_Click(object sender, EventArgs e)
        {
            if (CmbPrint.Text == "Export To Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdDispatchRpt.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }   

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            int SubGroup = 0;
            dt.Rows.Clear();
            GrdDispatchRpt.Rows.Count = 1;
            //if (dt.Rows.Count > 0)
            {
                //GrdDispatchRpt.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                GrdDispatchRpt.Rows.Count = 4;
                GrdDispatchRpt.Rows.Fixed = 4;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdDispatchRpt.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdDispatchRpt.AllowDragging = AllowDraggingEnum.Both;
                GrdDispatchRpt.AllowFreezing = AllowFreezingEnum.Both;
                //foreach (Column c in GrdDispatchRpt.Cols)
                //{
                //    c.AllowMerging = true;
                //}

                ////GrdDispatchRpt.AllowMerging = AllowMergingEnum.Free;
                ////for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                ////    GrdDispatchRpt.Cols[i].AllowMerging = true;
                ////for (int i = 0; i < GrdDispatchRpt.Rows.Fixed; i++)
                ////    GrdDispatchRpt.Rows[i].AllowMerging = true;

                //for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                //    GrdDispatchRpt[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy");

                //for (int i = 0; i < ChkProductList.Items.Count; i++)
                //{
                //    if (ChkProductList.GetItemChecked(i))
                //    {
                //        string str = (string)ChkProductList.Items[i];
                //        MessageBox.Show(str);
                //    }
                //}
                if (ChkProductList.CheckedItems.Count == 1)
                {
                    if (ChkProductList.GetItemChecked(0))
                    {
                        SubGroup = 1;
                        GrdDispatchRpt.Cols.Count = 22;
                        for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                            GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        GrdDispatchRpt[1, 0] = "Product";
                        for (int j = 1; j < 22; j++)
                            GrdDispatchRpt[1, j] = "GAS STOVE";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 1] = "TIRO 2 BURNER";
                        GrdDispatchRpt[2, 2] = "TIRO 2 BURNER";
                        GrdDispatchRpt[3, 1] = "GS S2 101 A";
                        GrdDispatchRpt[3, 2] = "GS S2 101 B";
                        GrdDispatchRpt[2, 3] = "TIRO 3 BURNER";
                        GrdDispatchRpt[3, 3] = "GS S3 102 A";
                        GrdDispatchRpt[2, 4] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[2, 5] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[3, 4] = "GS S3 103 A";
                        GrdDispatchRpt[3, 5] = "GS S3 103 B";
                        GrdDispatchRpt[2, 6] = "PRO FLAME 2 BURNER";
                        GrdDispatchRpt[3, 6] = "GS M2 104 A";
                        GrdDispatchRpt[2, 7] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[2, 8] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[3, 7] = "GS M3 105 A";
                        GrdDispatchRpt[3, 8] = "GS M3 105 B";
                        GrdDispatchRpt[2, 9] = "PRO FLAME 4 BURNER";
                        GrdDispatchRpt[3, 9] = "GS M4 106 A";
                        GrdDispatchRpt[2, 10] = "EDGE PETIT 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 107 A";
                        GrdDispatchRpt[2, 11] = "EDGE 2 BURNER";
                        GrdDispatchRpt[3, 11] = "GS G2 108 A";
                        GrdDispatchRpt[2, 12] = "EDGE PLUS 2 BURNER";
                        GrdDispatchRpt[3, 12] = "GS G2 109 A";
                        GrdDispatchRpt[2, 13] = "EDGE PLUS 2 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 13] = "GS G2 112 A";
                        GrdDispatchRpt[2, 14] = "EDGE 3 BURNER";
                        GrdDispatchRpt[2, 15] = "EDGE 3 BURNER";
                        GrdDispatchRpt[3, 14] = "GS G3 110 A";
                        GrdDispatchRpt[3, 15] = "GS G3 110 B";
                        GrdDispatchRpt[2, 16] = "EDGE 3 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 16] = "GS G3 113 A";
                        GrdDispatchRpt[2, 17] = "EDGE 4 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 17] = "GS G3 111 A";
                        GrdDispatchRpt[2, 18] = "MIRAGE 4 BURNER";
                        GrdDispatchRpt[3, 18] = "GS G4 117 A";
                        GrdDispatchRpt[2, 19] = "MIRAGE 3 BURNER";
                        GrdDispatchRpt[3, 19] = "GS G3 116 A";
                        GrdDispatchRpt[2, 20] = "TIRO PLUS 2 BURNER";
                        GrdDispatchRpt[3, 20] = "GS S2 114 A";
                        GrdDispatchRpt[2, 21] = "MIRAGE 2 BURNER";
                        GrdDispatchRpt[3, 21] = "GS G2 115 A";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["GSS2101AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["GSS2101BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["GSS3102AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 4] = dt.Rows[i]["GSS3103AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 5] = dt.Rows[i]["GSS3103BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 6] = dt.Rows[i]["GSM2104AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 7] = dt.Rows[i]["GSM3105AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 8] = dt.Rows[i]["GSM3105BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 9] = dt.Rows[i]["GSM4106AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 10] = dt.Rows[i]["GSG2107AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 11] = dt.Rows[i]["GSG2108AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 12] = dt.Rows[i]["GSG2109AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 13] = dt.Rows[i]["GSG2112AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 14] = dt.Rows[i]["GSG3110AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 15] = dt.Rows[i]["GSG3110BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 16] = dt.Rows[i]["GSG3113AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 17] = dt.Rows[i]["GSG3111AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 18] = dt.Rows[i]["GSG4117AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 19] = dt.Rows[i]["GSG3116AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 20] = dt.Rows[i]["GSS2114AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 21] = dt.Rows[i]["GSS2115AQty"].ToString();
                            }
                        }
                    }

                    else if (ChkProductList.GetItemChecked(2))
                    {
                        SubGroup = 3;
                        GrdDispatchRpt.Cols.Count = 6;
                        for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                            GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        GrdDispatchRpt[1, 0] = "Product";
                        for (int j = 0; j < 6; j++)
                            GrdDispatchRpt[1, j] = "WET GRINDER";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 3] = "TABLE TOP GRINDER(STONE)";
                        GrdDispatchRpt[3, 3] = "WG ST 303 A";
                        GrdDispatchRpt[2, 2] = "TABLE TOP GRINDER (SS)";
                        GrdDispatchRpt[3, 2] = "WG SS 302 A";
                        GrdDispatchRpt[2, 4] = "TABLE TOP GRINDER 110V (SS)";
                        GrdDispatchRpt[2, 1] = "TABLE TOP GRINDER (PC)";
                        GrdDispatchRpt[3, 1] = "WG PC 301 A";
                        GrdDispatchRpt[2, 5] = "TABLE TOP GRINDER 110V (PC)";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["WGPC301AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["WGSS302AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["WGST303AQty"].ToString();
                            }
                        }
                    }

                    else if (ChkProductList.GetItemChecked(1))
                    {
                        SubGroup = 2;
                        GrdDispatchRpt.Cols.Count = 7;
                        for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                            GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        GrdDispatchRpt[1, 0] = "Product";
                        for (int j = 0; j < 7; j++)
                            GrdDispatchRpt[1, j] = "PRESSURE COOKER";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 1] = "ALUMINIUM PRESSURE COOKER 2 LTR";
                        GrdDispatchRpt[3, 1] = "PC A2 201 A";
                        GrdDispatchRpt[2, 2] = "ALUMINIUM PRESSURE COOKER 3 LTR";
                        GrdDispatchRpt[3, 2] = "PC A3 202 A";
                        GrdDispatchRpt[2, 3] = "ALUMINIUM PRESSURE COOKER 5 LTR";
                        GrdDispatchRpt[3, 3] = "PC A5 203 A";
                        GrdDispatchRpt[2, 4] = "ALUMINIUM PRESSURE COOKER 7.5 LTR";
                        GrdDispatchRpt[3, 4] = "PC A7 204 A";
                        GrdDispatchRpt[2, 5] = "ALUMINIUM PRESSURE COOKER 3 LTR - IB";
                        GrdDispatchRpt[3, 5] = "PC I3 205 A";
                        GrdDispatchRpt[2, 6] = "ALUMINIUM PRESSURE COOKER 5 LTR - IB";
                        GrdDispatchRpt[3, 6] = "PC I5 206 A";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["PCA2201AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["PCA3202AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["PCA5203AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 4] = dt.Rows[i]["PCA7204AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 5] = dt.Rows[i]["PCI3205AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 6] = dt.Rows[i]["PCI5206AQty"].ToString();
                            }
                        }
                    }
                }
                else if (ChkProductList.CheckedItems.Count == 2) 
                {
                    if ((ChkProductList.GetItemChecked(0)) && (ChkProductList.GetItemChecked(2)))
                    {
                        SubGroup = 4;
                        GrdDispatchRpt.Cols.Count = 27;
                        for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                            GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        GrdDispatchRpt[1, 0] = "Product";
                        for (int j = 1; j < 22; j++)
                            GrdDispatchRpt[1, j] = "GAS STOVE";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 1] = "TIRO 2 BURNER";
                        GrdDispatchRpt[2, 2] = "TIRO 2 BURNER";
                        GrdDispatchRpt[3, 1] = "GS S2 101 A";
                        GrdDispatchRpt[3, 2] = "GS S2 101 B";
                        GrdDispatchRpt[2, 3] = "TIRO 3 BURNER";
                        GrdDispatchRpt[3, 3] = "GS S3 102 A";
                        GrdDispatchRpt[2, 4] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[2, 5] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[3, 4] = "GS S3 103 A";
                        GrdDispatchRpt[3, 5] = "GS S3 103 B";
                        GrdDispatchRpt[2, 6] = "PRO FLAME 2 BURNER";
                        GrdDispatchRpt[3, 6] = "GS M2 104 A";
                        GrdDispatchRpt[2, 7] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[2, 8] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[3, 7] = "GS M3 105 A";
                        GrdDispatchRpt[3, 8] = "GS M3 105 B";
                        GrdDispatchRpt[2, 9] = "PRO FLAME 4 BURNER";
                        GrdDispatchRpt[3, 9] = "GS M4 106 A";
                        GrdDispatchRpt[2, 10] = "EDGE PETIT 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 107 A";
                        GrdDispatchRpt[2, 11] = "EDGE 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 108 A";
                        GrdDispatchRpt[2, 12] = "EDGE PLUS 2 BURNER";
                        GrdDispatchRpt[3, 12] = "GS G2 109 A";
                        GrdDispatchRpt[2, 13] = "EDGE PLUS 2 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 13] = "GS G2 112 A";
                        GrdDispatchRpt[2, 14] = "EDGE 3 BURNER";
                        GrdDispatchRpt[2, 15] = "EDGE 3 BURNER";
                        GrdDispatchRpt[3, 14] = "GS G3 110 A";
                        GrdDispatchRpt[3, 15] = "GS G3 110 B";
                        GrdDispatchRpt[2, 16] = "EDGE 3 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 16] = "GS G3 113 A";
                        GrdDispatchRpt[2, 17] = "EDGE 4 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 17] = "GS G3 111 A";
                        GrdDispatchRpt[2, 18] = "MIRAGE 4 BURNER";
                        GrdDispatchRpt[3, 18] = "GS G4 117 A";
                        GrdDispatchRpt[2, 19] = "MIRAGE 3 BURNER";
                        GrdDispatchRpt[3, 19] = "GS G3 116 A";
                        GrdDispatchRpt[2, 20] = "TIRO PLUS 2 BURNER";
                        GrdDispatchRpt[3, 20] = "GS S2 114 A";
                        GrdDispatchRpt[2, 21] = "MIRAGE 2 BURNER";
                        GrdDispatchRpt[3, 21] = "GS G2 115 A";
                    
                        for (int j = 22; j < 27; j++)
                            GrdDispatchRpt[1, j] = "WET GRINDER";

                        GrdDispatchRpt[2, 22] = "TABLE TOP GRINDER (PC)";
                        GrdDispatchRpt[3, 22] = "WG PC 301 A";
                        GrdDispatchRpt[2, 23] = "TABLE TOP GRINDER (SS)";
                        GrdDispatchRpt[3, 23] = "WG SS 302 A";
                        GrdDispatchRpt[2, 24] = "TABLE TOP GRINDER(STONE)";
                        GrdDispatchRpt[3, 24] = "WG ST 303 A";
                        GrdDispatchRpt[2, 25] = "TABLE TOP GRINDER 110V (SS)";
                        GrdDispatchRpt[2, 26] = "TABLE TOP GRINDER 110V (PC)";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["GSS2101AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["GSS2101BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["GSS3102AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 4] = dt.Rows[i]["GSS3103AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 5] = dt.Rows[i]["GSS3103BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 6] = dt.Rows[i]["GSM2104AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 7] = dt.Rows[i]["GSM3105AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 8] = dt.Rows[i]["GSM3105BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 9] = dt.Rows[i]["GSM4106AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 10] = dt.Rows[i]["GSG2107AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 11] = dt.Rows[i]["GSG2108AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 12] = dt.Rows[i]["GSG2109AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 13] = dt.Rows[i]["GSG2112AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 14] = dt.Rows[i]["GSG3110AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 15] = dt.Rows[i]["GSG3110BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 16] = dt.Rows[i]["GSG3113AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 17] = dt.Rows[i]["GSG3111AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 18] = dt.Rows[i]["GSG4117AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 19] = dt.Rows[i]["GSG3116AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 20] = dt.Rows[i]["GSS2114AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 21] = dt.Rows[i]["GSS2115AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 22] = dt.Rows[i]["WGPC301AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 23] = dt.Rows[i]["WGSS302AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 24] = dt.Rows[i]["WGST303AQty"].ToString();
                            }
                        }
                    }

                    else if ((ChkProductList.GetItemChecked(0)) && (ChkProductList.GetItemChecked(1)))
                    {
                        SubGroup = 5;
                        GrdDispatchRpt.Cols.Count = 28;
                        for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                            GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        GrdDispatchRpt[1, 0] = "Product";

                        for (int j = 1; j < 22; j++)
                            GrdDispatchRpt[1, j] = "GAS STOVE";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 1] = "TIRO 2 BURNER";
                        GrdDispatchRpt[2, 2] = "TIRO 2 BURNER";
                        GrdDispatchRpt[3, 1] = "GS S2 101 A";
                        GrdDispatchRpt[3, 2] = "GS S2 101 B";
                        GrdDispatchRpt[2, 3] = "TIRO 3 BURNER";
                        GrdDispatchRpt[3, 3] = "GS S3 102 A";
                        GrdDispatchRpt[2, 4] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[2, 5] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[3, 4] = "GS S3 103 A";
                        GrdDispatchRpt[3, 5] = "GS S3 103 B";
                        GrdDispatchRpt[2, 6] = "PRO FLAME 2 BURNER";
                        GrdDispatchRpt[3, 6] = "GS M2 104 A";
                        GrdDispatchRpt[2, 7] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[2, 8] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[3, 7] = "GS M3 105 A";
                        GrdDispatchRpt[3, 8] = "GS M3 105 B";
                        GrdDispatchRpt[2, 9] = "PRO FLAME 4 BURNER";
                        GrdDispatchRpt[3, 9] = "GS M4 106 A";
                        GrdDispatchRpt[2, 10] = "EDGE PETIT 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 107 A";
                        GrdDispatchRpt[2, 11] = "EDGE 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 108 A";
                        GrdDispatchRpt[2, 12] = "EDGE PLUS 2 BURNER";
                        GrdDispatchRpt[3, 12] = "GS G2 109 A";
                        GrdDispatchRpt[2, 13] = "EDGE PLUS 2 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 13] = "GS G2 112 A";
                        GrdDispatchRpt[2, 14] = "EDGE 3 BURNER";
                        GrdDispatchRpt[2, 15] = "EDGE 3 BURNER";
                        GrdDispatchRpt[3, 14] = "GS G3 110 A";
                        GrdDispatchRpt[3, 15] = "GS G3 110 B";
                        GrdDispatchRpt[2, 16] = "EDGE 3 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 16] = "GS G3 113 A";
                        GrdDispatchRpt[2, 17] = "EDGE 4 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 17] = "GS G3 111 A";
                        GrdDispatchRpt[2, 18] = "MIRAGE 4 BURNER";
                        GrdDispatchRpt[3, 18] = "GS G4 117 A";
                        GrdDispatchRpt[2, 19] = "MIRAGE 3 BURNER";
                        GrdDispatchRpt[3, 19] = "GS G3 116 A";
                        GrdDispatchRpt[2, 20] = "TIRO PLUS 2 BURNER";
                        GrdDispatchRpt[3, 20] = "GS S2 114 A";
                        GrdDispatchRpt[2, 21] = "MIRAGE 2 BURNER";
                        GrdDispatchRpt[3, 21] = "GS G2 115 A";

                        for (int j = 22; j < 28; j++)
                            GrdDispatchRpt[1, j] = "PRESSURE COOKER";

                        GrdDispatchRpt[2, 22] = "ALUMINIUM PRESSURE COOKER 2 LTR";
                        GrdDispatchRpt[3, 22] = "PC A2 201 A";
                        GrdDispatchRpt[2, 23] = "ALUMINIUM PRESSURE COOKER 3 LTR";
                        GrdDispatchRpt[3, 23] = "PC A3 202 A";
                        GrdDispatchRpt[2, 24] = "ALUMINIUM PRESSURE COOKER 5 LTR";
                        GrdDispatchRpt[3, 24] = "PC A5 203 A";
                        GrdDispatchRpt[2, 25] = "ALUMINIUM PRESSURE COOKER 7.5 LTR";
                        GrdDispatchRpt[3, 25] = "PC A7 204 A";
                        GrdDispatchRpt[2, 26] = "ALUMINIUM PRESSURE COOKER 3 LTR - IB";
                        GrdDispatchRpt[3, 26] = "PC I3 205 A";
                        GrdDispatchRpt[2, 27] = "ALUMINIUM PRESSURE COOKER 5 LTR - IB";
                        GrdDispatchRpt[3, 27] = "PC I5 206 A";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["GSS2101AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["GSS2101BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["GSS3102AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 4] = dt.Rows[i]["GSS3103AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 5] = dt.Rows[i]["GSS3103BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 6] = dt.Rows[i]["GSM2104AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 7] = dt.Rows[i]["GSM3105AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 8] = dt.Rows[i]["GSM3105BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 9] = dt.Rows[i]["GSM4106AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 10] = dt.Rows[i]["GSG2107AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 11] = dt.Rows[i]["GSG2108AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 12] = dt.Rows[i]["GSG2109AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 13] = dt.Rows[i]["GSG2112AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 14] = dt.Rows[i]["GSG3110AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 15] = dt.Rows[i]["GSG3110BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 16] = dt.Rows[i]["GSG3113AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 17] = dt.Rows[i]["GSG3111AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 18] = dt.Rows[i]["GSG4117AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 19] = dt.Rows[i]["GSG3116AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 20] = dt.Rows[i]["GSS2114AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 21] = dt.Rows[i]["GSS2115AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 22] = dt.Rows[i]["PCA2201AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 23] = dt.Rows[i]["PCA3202AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 24] = dt.Rows[i]["PCA5203AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 25] = dt.Rows[i]["PCA7204AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 26] = dt.Rows[i]["PCI3205AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 27] = dt.Rows[i]["PCI5206AQty"].ToString();
                            }
                        }
                    }

                    else if ((ChkProductList.GetItemChecked(1)) && (ChkProductList.GetItemChecked(2)))
                    {
                        SubGroup = 6;
                        GrdDispatchRpt.Cols.Count = 12;
                        for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                            GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                        GrdDispatchRpt[1, 0] = "Product";

                        for (int j = 0; j < 7; j++)
                            GrdDispatchRpt[1, j] = "PRESSURE COOKER";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 1] = "ALUMINIUM PRESSURE COOKER 2 LTR";
                        GrdDispatchRpt[3, 1] = "PC A2 201 A";
                        GrdDispatchRpt[2, 2] = "ALUMINIUM PRESSURE COOKER 3 LTR";
                        GrdDispatchRpt[3, 2] = "PC A3 202 A";
                        GrdDispatchRpt[2, 3] = "ALUMINIUM PRESSURE COOKER 5 LTR";
                        GrdDispatchRpt[3, 3] = "PC A5 203 A";
                        GrdDispatchRpt[2, 4] = "ALUMINIUM PRESSURE COOKER 7.5 LTR";
                        GrdDispatchRpt[3, 4] = "PC A7 204 A";
                        GrdDispatchRpt[2, 5] = "ALUMINIUM PRESSURE COOKER 3 LTR - IB";
                        GrdDispatchRpt[3, 5] = "PC I3 205 A";
                        GrdDispatchRpt[2, 6] = "ALUMINIUM PRESSURE COOKER 5 LTR - IB";
                        GrdDispatchRpt[3, 6] = "PC I5 206 A";

                        for (int j = 7; j < 12; j++)
                            GrdDispatchRpt[1, j] = "WET GRINDER";

                        GrdDispatchRpt[2, 7] = "TABLE TOP GRINDER (PC)";
                        GrdDispatchRpt[3, 7] = "WG PC 301 A";
                        GrdDispatchRpt[2, 8] = "TABLE TOP GRINDER (SS)";
                        GrdDispatchRpt[3, 8] = "WG SS 302 A";
                        GrdDispatchRpt[2, 9] = "TABLE TOP GRINDER(STONE)";
                        GrdDispatchRpt[3, 9] = "WG ST 303 A";
                        GrdDispatchRpt[2, 10] = "TABLE TOP GRINDER 110V (SS)";
                        GrdDispatchRpt[2, 11] = "TABLE TOP GRINDER 110V (PC)";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["PCA2201AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["PCA3202AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["PCA5203AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 4] = dt.Rows[i]["PCA7204AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 5] = dt.Rows[i]["PCI3205AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 6] = dt.Rows[i]["PCI5206AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 7] = dt.Rows[i]["WGPC301AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 8] = dt.Rows[i]["WGSS302AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 9] = dt.Rows[i]["WGST303AQty"].ToString();
                            }
                        }
                    }
                }
                else if (ChkProductList.CheckedItems.Count == 3)
                {
                    SubGroup = 7;
                    GrdDispatchRpt.Cols.Count = 33;
                    for (int i = 0; i < GrdDispatchRpt.Cols.Count; i++)
                        GrdDispatchRpt[0, i] = "ISMART  " + SW.AccountYear().ToString();
                    GrdDispatchRpt[1, 0] = "Product";

                        for (int j = 1; j < 22; j++)
                            GrdDispatchRpt[1, j] = "GAS STOVE";

                        GrdDispatchRpt[2, 0] = "Category";
                        GrdDispatchRpt[3, 0] = "Model";
                        GrdDispatchRpt[2, 1] = "TIRO 2 BURNER";
                        GrdDispatchRpt[2, 2] = "TIRO 2 BURNER";
                        GrdDispatchRpt[3, 1] = "GS S2 101 A";
                        GrdDispatchRpt[3, 2] = "GS S2 101 B";
                        GrdDispatchRpt[2, 3] = "TIRO 3 BURNER";
                        GrdDispatchRpt[3, 3] = "GS S3 102 A";
                        GrdDispatchRpt[2, 4] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[2, 5] = "TIRO PLUS 3 BURNER";
                        GrdDispatchRpt[3, 4] = "GS S3 103 A";
                        GrdDispatchRpt[3, 5] = "GS S3 103 B";
                        GrdDispatchRpt[2, 6] = "PRO FLAME 2 BURNER";
                        GrdDispatchRpt[3, 6] = "GS M2 104 A";
                        GrdDispatchRpt[2, 7] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[2, 8] = "PRO FLAME 3 BURNER";
                        GrdDispatchRpt[3, 7] = "GS M3 105 A";
                        GrdDispatchRpt[3, 8] = "GS M3 105 B";
                        GrdDispatchRpt[2, 9] = "PRO FLAME 4 BURNER";
                        GrdDispatchRpt[3, 9] = "GS M4 106 A";
                        GrdDispatchRpt[2, 10] = "EDGE PETIT 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 107 A";
                        GrdDispatchRpt[2, 11] = "EDGE 2 BURNER";
                        GrdDispatchRpt[3, 10] = "GS G2 108 A";
                        GrdDispatchRpt[2, 12] = "EDGE PLUS 2 BURNER";
                        GrdDispatchRpt[3, 12] = "GS G2 109 A";
                        GrdDispatchRpt[2, 13] = "EDGE PLUS 2 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 13] = "GS G2 112 A";
                        GrdDispatchRpt[2, 14] = "EDGE 3 BURNER";
                        GrdDispatchRpt[2, 15] = "EDGE 3 BURNER";
                        GrdDispatchRpt[3, 14] = "GS G3 110 A";
                        GrdDispatchRpt[3, 15] = "GS G3 110 B";
                        GrdDispatchRpt[2, 16] = "EDGE 3 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 16] = "GS G3 113 A";
                        GrdDispatchRpt[2, 17] = "EDGE 4 BURNER AUTO IGNATION";
                        GrdDispatchRpt[3, 17] = "GS G3 111 A";
                        GrdDispatchRpt[2, 18] = "MIRAGE 4 BURNER";
                        GrdDispatchRpt[3, 18] = "GS G4 117 A";
                        GrdDispatchRpt[2, 19] = "MIRAGE 3 BURNER";
                        GrdDispatchRpt[3, 19] = "GS G3 116 A";
                        GrdDispatchRpt[2, 20] = "TIRO PLUS 2 BURNER";
                        GrdDispatchRpt[3, 20] = "GS S2 114 A";
                        GrdDispatchRpt[2, 21] = "MIRAGE 2 BURNER";
                        GrdDispatchRpt[3, 21] = "GS G2 115 A";
                    


                    for (int j = 22; j < 28; j++)
                        GrdDispatchRpt[1, j] = "PRESSURE COOKER";

                    GrdDispatchRpt[2, 22] = "ALUMINIUM PRESSURE COOKER 2 LTR";
                    GrdDispatchRpt[3, 22] = "PC A2 201 A";
                    GrdDispatchRpt[2, 23] = "ALUMINIUM PRESSURE COOKER 3 LTR";
                    GrdDispatchRpt[3, 23] = "PC A3 202 A";
                    GrdDispatchRpt[2, 24] = "ALUMINIUM PRESSURE COOKER 5 LTR";
                    GrdDispatchRpt[3, 24] = "PC A5 203 A";
                    GrdDispatchRpt[2, 25] = "ALUMINIUM PRESSURE COOKER 7.5 LTR";
                    GrdDispatchRpt[3, 25] = "PC A7 204 A";
                    GrdDispatchRpt[2, 26] = "ALUMINIUM PRESSURE COOKER 3 LTR - IB";
                    GrdDispatchRpt[3, 26] = "PC I3 205 A";
                    GrdDispatchRpt[2, 27] = "ALUMINIUM PRESSURE COOKER 5 LTR - IB";
                    GrdDispatchRpt[3, 27] = "PC I5 206 A";


                        for (int j = 28; j < 33; j++)
                            GrdDispatchRpt[1, j] = "WET GRINDER";

                        GrdDispatchRpt[2, 28] = "TABLE TOP GRINDER (PC)";
                        GrdDispatchRpt[3, 28] = "WG PC 301 A";
                        GrdDispatchRpt[2, 29] = "TABLE TOP GRINDER (SS)";
                        GrdDispatchRpt[3, 29] = "WG SS 302 A";
                        GrdDispatchRpt[2, 30] = "TABLE TOP GRINDER(STONE)";
                        GrdDispatchRpt[3, 30] = "WG ST 303 A";
                        GrdDispatchRpt[2, 31] = "TABLE TOP GRINDER 110V (SS)";
                        GrdDispatchRpt[2, 32] = "TABLE TOP GRINDER 110V (PC)";

                        dt = BL.SelectDespatchDetails(TxtLocationCode.Text, Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy"), CmbJC.Text, SubGroup);

                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                GrdDispatchRpt.Rows.Add();

                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 0] = (dt.Rows[i]["CustomerCode"] + "-" + dt.Rows[i]["CustomerName"]).ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 1] = dt.Rows[i]["GSS2101AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 2] = dt.Rows[i]["GSS2101BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 3] = dt.Rows[i]["GSS3102AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 4] = dt.Rows[i]["GSS3103AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 5] = dt.Rows[i]["GSS3103BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 6] = dt.Rows[i]["GSM2104AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 7] = dt.Rows[i]["GSM3105AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 8] = dt.Rows[i]["GSM3105BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 9] = dt.Rows[i]["GSM4106AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 10] = dt.Rows[i]["GSG2107AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 11] = dt.Rows[i]["GSG2108AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 12] = dt.Rows[i]["GSG2109AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 13] = dt.Rows[i]["GSG2112AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 14] = dt.Rows[i]["GSG3110AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 15] = dt.Rows[i]["GSG3110BQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 16] = dt.Rows[i]["GSG3113AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 17] = dt.Rows[i]["GSG3111AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 18] = dt.Rows[i]["GSG4117AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 19] = dt.Rows[i]["GSG3116AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 20] = dt.Rows[i]["GSS2114AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 21] = dt.Rows[i]["GSS2115AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 22] = dt.Rows[i]["PCA2201AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 23] = dt.Rows[i]["PCA3202AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 24] = dt.Rows[i]["PCA5203AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 25] = dt.Rows[i]["PCA7204AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 26] = dt.Rows[i]["PCI3205AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 27] = dt.Rows[i]["PCI5206AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 28] = dt.Rows[i]["WGPC301AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 29] = dt.Rows[i]["WGSS302AQty"].ToString();
                                GrdDispatchRpt[GrdDispatchRpt.Rows.Count - 1, 30] = dt.Rows[i]["WGST303AQty"].ToString();
                            }
                        }
                }

                GrdDispatchRpt.Rows[0].AllowMerging = true;
                GrdDispatchRpt.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdDispatchRpt.Rows[1].AllowMerging = true;
                GrdDispatchRpt.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdDispatchRpt.Rows[2].AllowMerging = true;
                GrdDispatchRpt.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdDispatchRpt.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                ////GrdDispatchRpt.AllowSorting = AllowSortingEnum.None;
                //////GrdDispatchRpt.AllowMerging = AllowMergingEnum.Nodes;
                //////c1FlexGrid1.SelectionMode = SelectionModeEnum.Cell;
                GrdDispatchRpt.ExtendLastCol = true;
                //////GrdDispatchRpt.Cols[0].Width = GrdDispatchRpt.Cols.DefaultSize / 4;
                GrdDispatchRpt.Tree.Style = TreeStyleFlags.Simple;
                GrdDispatchRpt.Tree.Column = 0;

                // set up grid styles
                ////GrdDispatchRpt.Styles.Normal.Border.Style = BorderStyleEnum.None;
                ////GrdDispatchRpt.Styles.Normal.Trimming = StringTrimming.EllipsisCharacter;


                // calculate three levels of totals
                if (dt.Rows.Count > 0)
                {
                    for (int c = 1; c < GrdDispatchRpt.Cols.Count; c++)
                    {
                        GrdDispatchRpt.Subtotal(AggregateEnum.Sum, 0, -1, c, dt.Rows[0]["LocationCode"] + "-" + dt.Rows[0]["LocationName"]);
                    }
                }

                //int totalOn = fg.Cols.Count - 1;
                //GrdDispatchRpt.Subtotal(AggregateEnum.Sum, 0, 0, 10, "Grand Total");
                //GrdDispatchRpt.Subtotal(AggregateEnum.Sum, 0, 0, 11, "Grand Total");
                //GrdDispatchRpt.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //GrdDispatchRpt.Tree.Show(1);

                // auto size the grid to accommodate tree
                GrdDispatchRpt.AutoSizeCols();
                GrdDispatchRpt.AutoSizeCols(1, 1, 1000, 0, 30, AutoSizeFlags.IgnoreHidden);
                GrdDispatchRpt.Cols[0].Width = 200;
                //GrdDispatchRpt.Cols[7].Width = 200;                

            }

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
            GrdDispatchRpt.Rows.Count = 1;
            ChkAll.Checked = false;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdDispatchRpt.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdDispatchRpt.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void ChkAll_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkAll.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchDetails");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label3, lblHelp, 0);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchDetails");
                    FrmV.Show(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "DespatchDetails");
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
    }
}
