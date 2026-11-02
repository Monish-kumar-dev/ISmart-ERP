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
    public partial class FrmVendorRating : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();

        public FrmVendorRating()
        {
            InitializeComponent();
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocation.Text == "")
            {
                MessageBox.Show("Please Select the location Code !", SW.strCompanyName);
                TxtLocation.Focus();
                return;
            }
            if (CmbVendorType.Text == "")
            {
                MessageBox.Show("Please Select the Vendortype !", SW.strCompanyName);
                CmbVendorType.Focus();
                return;
            }
            else
            {
                LoadVendorRating();
            }
        }
        private void LoadVendorRating()
        {
            try
            {
                DataTable dt = new DataTable();
                DataTable dt1 = new DataTable();

                this.GrdVendorRating.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);



                //GrdVendorRating.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictRows;
                //GrdVendorRating.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;



                GrdVendorRating.Rows = 0;
                GrdVendorRating.Rows = 4;
                GrdVendorRating.FixedRows = 3;
                GrdVendorRating.Cols = 0;
                GrdVendorRating.Cols = 9;
                //GrdVendorRating.FixedCols = 7;



                GrdVendorRating.AllowMerging = AllowMergingEnum.FixedOnly;
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 0, GrdVendorRating.Cols - 1, true);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdVendorRating.Cols - 1, SW.strCompanyName);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 0, 0, GrdVendorRating.Cols - 1, Color.LightGreen);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdVendorRating.Cols - 1, TextAlignEnum.CenterCenter);


                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 1, 0, 1, GrdVendorRating.Cols - 1, true);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdVendorRating.Cols - 1, "SUPPLIER  DELIVERY  AND  QUALITY  RATING  REPORT" + " - " + "" + TxtYear.Text + " - " + TxtCmbMonth.Text);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 0, 1, GrdVendorRating.Cols - 1, Color.LightBlue);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 1, 0, 1, GrdVendorRating.Cols - 1, TextAlignEnum.CenterCenter);


                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 1, 2, 1, "Month");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 2, 2, 2, "Vendor Name");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 3, 2, 4, "Quality Rating - (60)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 5, 2, 6, "Delivery Rating - (40)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 7, 2, 7, "Total Rating - (100)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 8, 2, 8, "Supplier Performence");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 2, 1, 2, GrdVendorRating.Cols - 1, Color.LightGray);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 2, 0, 2, GrdVendorRating.Cols - 1, TextAlignEnum.CenterCenter);



                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 1, 3, 1, "");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 2, 3, 2, "");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 3, 3, 3, "PPM - (50)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 4, 3, 4, "QI - (10)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 5, 3, 5, "Supply Rating - (30)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 6, 3, 6, "Premium Freight - (10)");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 3, 7, 3, 8, "");
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 3, 1, 3, GrdVendorRating.Cols - 1, Color.LightGray);
                GrdVendorRating.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 3, 0, 3, GrdVendorRating.Cols - 1, TextAlignEnum.CenterCenter);



                GrdVendorRating.set_MergeRow(0, true);
                GrdVendorRating.set_MergeRow(1, true);
                GrdVendorRating.set_MergeRow(2, true);
                GrdVendorRating.set_MergeRow(3, true);

                GrdVendorRating.set_MergeCol(0, true);
                GrdVendorRating.set_MergeCol(1, true);
                GrdVendorRating.set_MergeCol(2, true);
                GrdVendorRating.set_MergeCol(3, true);
                GrdVendorRating.set_MergeCol(4, true);
                GrdVendorRating.set_MergeCol(5, true);
                GrdVendorRating.set_MergeCol(6, true);
                GrdVendorRating.set_MergeCol(7, true);
                GrdVendorRating.set_MergeCol(8, true);



                GrdVendorRating.set_MergeRow(0, true);
                GrdVendorRating.set_MergeRow(1, true);
                GrdVendorRating.set_MergeRow(2, true);
                GrdVendorRating.set_MergeRow(3, true);

                GrdVendorRating.set_ColWidth(0, 50);
                GrdVendorRating.set_ColWidth(1, 150);
                GrdVendorRating.set_ColWidth(2, 150);
                GrdVendorRating.set_ColWidth(3, 150);
                GrdVendorRating.set_ColWidth(4, 150);
                GrdVendorRating.set_ColWidth(5, 150);
                GrdVendorRating.set_ColWidth(6, 150);
                GrdVendorRating.set_ColWidth(7, 150);
                GrdVendorRating.set_ColWidth(8, 150);


                dt = Bl.SelectVendorRate(TxtLocation.Text, TxtVenCo.Text, TxtYear.Text, TxtCmbMonth.Text, CmbVendorType.Text);


                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdVendorRating.Rows = GrdVendorRating.Rows + 1;
                        GrdVendorRating[i + 4, 0] = dt.Rows[i]["RowNumber"].ToString();
                        GrdVendorRating[i + 4, 1] = dt.Rows[i]["Year"].ToString() + " - " + dt.Rows[i]["Month"].ToString();
                        GrdVendorRating[i + 4, 2] = dt.Rows[i]["SCName"].ToString();
                        GrdVendorRating[i + 4, 3] = dt.Rows[i]["PPMPoints"].ToString();
                        GrdVendorRating[i + 4, 4] = dt.Rows[i]["QIPoints"].ToString();
                        GrdVendorRating[i + 4, 5] = dt.Rows[i]["SupplyRatingPoints"].ToString();
                        GrdVendorRating[i + 4, 6] = dt.Rows[i]["FrightPoints"].ToString();
                        GrdVendorRating[i + 4, 7] = dt.Rows[i]["Total"].ToString();
                        GrdVendorRating[i + 4, 8] = dt.Rows[i]["Grade"].ToString();
                    }
                }
                //SW.SWRowHeaderNocomp1(GrdVendorRating);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtYear_TextChanged(object sender, EventArgs e)
        {
            /*if (TxtLocation.Text == "")
            {
                MessageBox.Show("Please Select the location Code !", SW.strCompanyName);
                TxtLocation.Focus();
                return;
            }*/
        }

        private void TxtCmbMonth_SelectedIndexChanged(object sender, EventArgs e)
        {
            /*if (TxtYear.Text == "")
            {
                MessageBox.Show("Please Select the Year !", SW.strCompanyName);
                TxtYear.Focus();
                return;
            }*/
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "LocationCode":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location ", "LocationCode", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "VendorCode":
                        if (CmbVendorType.Text == "Subcontractor")
                        {
                            SW.SWComSearch("select distinct ScCode,SCName from Tbl_scinsphd", "VendorCode", "ScCode", "SCName", this, "", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a, Tbl_VendorHd b where a.SuppCode=b.PartyCode", "VendorCode", "a.SuppCode", "b.PartyName", this, "where", "Vendor Code", "Vendor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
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

                    case "LocationCode":
                        TxtLocation.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "VendorCode":
                        TxtVenCo.Text = FrmView.listvar;
                        TxtVenName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("LocationCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VendorRating");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VendorRating");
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

        private void TxtLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("LocationCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VendorRating");
                    FrmV.Show(this);
                    
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVenCo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocation.Text != "")
                {
                    Callsearch("VendorCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VendorRating");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Please Select the location Code !", SW.strCompanyName);
                    TxtLocation.Focus();
                    return;
                }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVenCo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocation.Text != "")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("VendorCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VendorRating");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select the location Code !", SW.strCompanyName);
                    TxtLocation.Focus();
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtVenCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocation.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("VendorCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "VendorRating");
                        FrmV.Show(this);

                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Please Select the location Code !", SW.strCompanyName);
                    TxtLocation.Focus();
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocation.Clear();
            TxtLocationName.Clear();
            TxtVenCo.Clear();
            TxtVenName.Clear();
            TxtYear.Clear();
            TxtCmbMonth.SelectedIndex = -1;
            TxtLocation.Focus();
            CmbVendorType.SelectedIndex = -1;
        }

        private void FrmVendorRating_Load(object sender, EventArgs e)
        {
            TxtLocation.Focus();
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdVendorRating.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdVendorRating.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdVendorRating.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) &&
            (e.KeyChar != '.'))
            {
                e.Handled = true;
            }
        }
    }
}
