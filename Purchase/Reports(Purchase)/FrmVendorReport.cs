using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using C1.Win.C1FlexGrid.Classic;
using System.Drawing.Printing;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmVendorReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable dt = new DataTable();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmVendorReport()
        {
            InitializeComponent();
        }

        

       

      

        public void gridfill()
        {
           
            GrdVendor.Rows = 1;
            GrdVendor.Cols = 22;
            //  GrdCustInsp.FrozenCols = 3;
            GrdVendor[0, 0] = "SNo";
            GrdVendor[0, 1] = "Party Code";
            GrdVendor[0, 2] = "Party Name";

            GrdVendor[0, 3] = "Type of Concern";

            GrdVendor[0, 4] =  "Import Vendor";

            GrdVendor[0, 5] =  "Company Type";
            GrdVendor[0, 6] = "Office Address1";
            GrdVendor[0, 7] = "City";
            GrdVendor[0, 8] = "State";
            GrdVendor[0, 9] = "Country";
            GrdVendor[0, 10] = "PinCode";
            GrdVendor[0, 11] = "Office Phone";
            GrdVendor[0, 12] = "MobileNo";
            GrdVendor[0, 13] = "Office Email";
            GrdVendor[0, 14] = "Factory Address1";
            GrdVendor[0, 15] = "City";
            GrdVendor[0, 16] = "State";
            GrdVendor[0, 17] = "Pincode";
            GrdVendor[0, 18] = "Factory Phone";
            GrdVendor[0, 19] = "Factory Fax";
            GrdVendor[0, 20] = "MobileNo1";
            GrdVendor[0, 21] = "Email";


            CellStyle cs = GrdVendor.Styles.Add("First");
            cs.Font = new Font(GrdVendor.Font, FontStyle.Bold);
            //GrdVendor.Rows[0].Style = cs;
            //GrdVendor.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdVendor.Rows = GrdVendor.Rows + 1;
                    GrdVendor[GrdVendor.Rows - 1, 0] = dt.Rows[i]["SNo"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 1] = dt.Rows[i]["PartyCode"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 2] = dt.Rows[i]["PartyName"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 3] = dt.Rows[i]["TypeConcern"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 4] = dt.Rows[i]["ImportVendor"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 5] = dt.Rows[i]["CompanyType"].ToString();

                    GrdVendor[GrdVendor.Rows - 1, 6] = dt.Rows[i]["OfficeAddress1"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 7] = dt.Rows[i]["City"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 8] = dt.Rows[i]["State"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 9] = dt.Rows[i]["Country"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 10] = dt.Rows[i]["PinCode"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 11] = dt.Rows[i]["OfficePhone"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 12] = dt.Rows[i]["MobileNo"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 13] = dt.Rows[i]["OfficeEmail"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 14] = dt.Rows[i]["FactoryAddress1"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 15] = dt.Rows[i]["City"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 16] = dt.Rows[i]["State"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 17] = dt.Rows[i]["Pincode"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 18] = dt.Rows[i]["FactoryPhone"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 19] = dt.Rows[i]["FactoryFax"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 20] = dt.Rows[i]["MobileNo1"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 21] = dt.Rows[i]["Email"].ToString();




                    //GrdVendor.Subtotal(AggregateEnum.Clear);
                    //for (int c = 9; c < 15; c++)
                    //{
                    //    GrdVendor.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //    GrdVendor.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //}

                    ////   GrdCustInsp[GrdCustInsp.Rows - 1, 14] = SW.SWGet_NameTwo("Qty", "ViwCustGrnPnd", "GrnNo", DT.Rows[i]["GrnNo"].ToString(), "Itemcode",DT.Rows[i]["ItemCode"].ToString());

                    //GrdVendor.AutoSizeCols();
                }
            }
        }
        

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Supplier":
                        if (Cmbtype.Text == "Supplier")
                            SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd where PartyType = 'Supplier'", "Supplier", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "SubContractor")
                            SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where PartyType = 'SubContractor'", "Supplier", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "Service Provider")
                            SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where PartyType = 'Service Provider'", "Supplier", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        else if (Cmbtype.Text == "Both")
                            SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd  where PartyType = 'Both'", "Supplier", "PartyCode", "PartyName", this, "", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                      
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            //FrmVendorReport
            try
            {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Supplier":
                        if (Cmbtype.Text == "Supplier" || Cmbtype.Text == "SubContractor" || Cmbtype.Text == "Service Provider" || Cmbtype.Text == "Both")
                        {
                            TxtPartyCode.Text = FrmView.listvar;
                            TxtPartyName.Text = FrmView.ListSubVar;
                        }
                      
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message );
            }
        }

     

        private void btnHome_Click(object sender, EventArgs e)
        {
            if (TxtPartyCode.Text == "" && Cmbtype.Text == "")
            {
                MessageBox.Show("Select of Type is Must");
            }
            if (TxtPartyCode.Text != "")
            {

                DataTable DtProcess = new DataTable();
                DataTable DtFG = new DataTable();
                DataTable DtData1 = new DataTable();
                dt.Rows.Clear();




                dt = BL.SelectVendorRpt(TxtPartyCode.Text, TxtPartyName.Text, Cmbtype.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();
                }
                else
                {
                    MessageBox.Show("No Records Found");
                }

                //  GrdVendor.DataSource = dt;



                //GrdVendor.Rows = 1;
                //GrdVendor.Cols = 22;
                ////  GrdCustInsp.FrozenCols = 3;
                //GrdVendor[0, 0] = "SNo";
                //GrdVendor[0, 1] = "PartyCode";
                //GrdVendor[0, 2] = "PartyName";
                //GrdVendor[0, 3] = "TypeConcern";
                //GrdVendor[0, 4] = "ImportVendor";
                //GrdVendor[0, 5] = "CompanyType";
                //GrdVendor[0, 6] = "OfficeAddress1";
                //GrdVendor[0, 7] = "City";
                //GrdVendor[0, 8] = "State";
                //GrdVendor[0, 9] = "Country";
                //GrdVendor[0, 10] = "PinCode";
                //GrdVendor[0, 11] = "OfficePhone";
                //GrdVendor[0, 12] = "MobileNo";
                //GrdVendor[0, 13] = "OfficeEmail";
                //GrdVendor[0, 14] = "FactoryAddress1";
                //GrdVendor[0, 15] = "City1";
                //GrdVendor[0, 16] = "State1";
                //GrdVendor[0, 17] = "Pincode1";
                //GrdVendor[0, 18] = "FactoryPhone";
                //GrdVendor[0, 19] = "FactoryFax";
                //GrdVendor[0, 20] = "MobileNo1";
                //GrdVendor[0, 21] = "Email";



                //if (dt.Rows.Count > 0)
                //{
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        GrdVendor.Rows = GrdVendor.Rows + 1;
                //        GrdVendor[GrdVendor.Rows - 1, 0] = dt.Rows[i]["SNo"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 1] = dt.Rows[i]["PartyCode"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 2] = dt.Rows[i]["PartyName"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 3] = dt.Rows[i]["TypeConcern"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 4] = dt.Rows[i]["ImportVendor"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 5] = dt.Rows[i]["CompanyType"].ToString();

                //        GrdVendor[GrdVendor.Rows - 1, 6] = dt.Rows[i]["OfficeAddress1"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 7] = dt.Rows[i]["City"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 8] = dt.Rows[i]["State"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 9] = dt.Rows[i]["Country"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 10] = dt.Rows[i]["PinCode"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 11] = dt.Rows[i]["OfficePhone"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 12] = dt.Rows[i]["MobileNo"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 13] = dt.Rows[i]["OfficeEmail"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 14] = dt.Rows[i]["FactoryAddress1"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 15] = dt.Rows[i]["City1"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 16] = dt.Rows[i]["State1"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 17] = dt.Rows[i]["Pincode1"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 18] = dt.Rows[i]["FactoryPhone"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 19] = dt.Rows[i]["FactoryFax"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 20] = dt.Rows[i]["MobileNo1"].ToString();
                //        GrdVendor[GrdVendor.Rows - 1, 21] = dt.Rows[i]["Email"].ToString();




                //        //GrdVendor.Subtotal(AggregateEnum.Clear);
                //        //for (int c = 9; c < 15; c++)
                //        //{
                //        //    GrdVendor.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                //        //    GrdVendor.SubtotalPosition = SubtotalPositionEnum.BelowData;
                //        //}

                //        ////   GrdCustInsp[GrdCustInsp.Rows - 1, 14] = SW.SWGet_NameTwo("Qty", "ViwCustGrnPnd", "GrnNo", DT.Rows[i]["GrnNo"].ToString(), "Itemcode",DT.Rows[i]["ItemCode"].ToString());

                //        //GrdVendor.AutoSizeCols();
                //    }
                //}
                //if (dt.Rows.Count > 0)
                //{
                //    gridfill();
                //}
                //else
                //{
                //    //    GrdCustInsp[GrdCustInsp.Rows - 1, 4] = SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                //    //SW.SWRowHeaderNocomp(c1FlexGrid1);
                //    MessageBox.Show("No Records Found");
                //}
                GrdVendor.AutoSizeCols();
            }
            if (Cmbtype.Text == "All")
            {
                dt = BL.SelectVendorRpt(TxtPartyCode.Text, TxtPartyName.Text, Cmbtype.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();
                    GrdVendor.AutoSizeCols();
                }
                //GrdVendor.DataSource = dt;
            }
            else if (Cmbtype.Text == "Supplier")
            {
                dt = BL.SelectVendorRpt(TxtPartyCode.Text, TxtPartyName.Text, Cmbtype.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();
                    GrdVendor.AutoSizeCols();
                }
                //  GrdVendor.DataSource = dt;
            }
            else if (Cmbtype.Text == "SubContractor")
            {
                dt = BL.SelectVendorRpt(TxtPartyCode.Text, TxtPartyName.Text, Cmbtype.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();
                    GrdVendor.AutoSizeCols();
                }
                //GrdVendor.DataSource = dt;
            }
            else if (Cmbtype.Text == "Both")
            {
                dt = BL.SelectVendorRpt(TxtPartyCode.Text, TxtPartyName.Text, Cmbtype.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();
                    GrdVendor.AutoSizeCols();
                }
                //GrdVendor.DataSource = dt;
            }
            else if (Cmbtype.Text == "Service Provider")
            {
                dt = BL.SelectVendorRpt(TxtPartyCode.Text, TxtPartyName.Text, Cmbtype.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();
                    GrdVendor.AutoSizeCols();
                }
                //GrdVendor.DataSource = dt;
            }
                    

          
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            Cmbtype.SelectedIndex = -1;
            GrdVendor.Rows = 1;
            TxtPartyCode.Text = "";
            TxtPartyName.Text = "";
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            int gridcount = 0;


            if (Cmbtype.Text == "Supplier" || Cmbtype.Text == "SubContractor" || Cmbtype.Text == "Service Provider" || Cmbtype.Text == "Both")
            {
                //if ( TxtPartyCode.Text == "")
                //{
                //    MessageBox.Show("Please Process a type to Export Excel");
                //}
                //else
                //{
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdVendor.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
                //}
            }
            else
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdVendor.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
            }
        }

      

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {

            if (Cmbtype.Text != "")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmVendorReport");
                FrmV.ShowDialog(this);
            }
            else
                MessageBox.Show("Please Select the type");
        }

        private void TxtPartyCode_Enter(object sender, EventArgs e)
        {
            lblhelp.Visible = true;
        }

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (Cmbtype.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmVendorReport");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
                MessageBox.Show("Please Select the type");
        }

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (Cmbtype.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmVendorReport");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
                MessageBox.Show("Please Select the type");

        }

        private void TxtPartyCode_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void FrmVendorReport_Load(object sender, EventArgs e)
        {

        }
    }
}
