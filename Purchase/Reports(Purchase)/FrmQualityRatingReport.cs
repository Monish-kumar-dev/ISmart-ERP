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
    public partial class FrmQualityRatingReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        DataTable dt = new DataTable();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        public FrmQualityRatingReport()
        {
            InitializeComponent();
        }      
            
        public void gridfill()
        {
           
            GrdVendor.Rows = 1;
            GrdVendor.Cols = 17;
            //  GrdCustInsp.FrozenCols = 3;
            //GrdVendor.set_ColWidth(10, 2);
            //GrdVendor.set_ColWidth(11, 2);
            //GrdVendor.set_ColWidth(12, 2);
            //GrdVendor.set_ColWidth(10, 2);
            GrdVendor.set_RowHeight(0, 40);
            GrdVendor[0, 0] = "SNo";
            GrdVendor[0, 1] = "Supplier Code";
            GrdVendor[0, 2] = "Supplier Name";
            GrdVendor[0, 3] = "Item Code";
            GrdVendor[0, 4] =  "Customer PartNo";
            GrdVendor[0, 5] =  "Item Name";
            GrdVendor[0, 6] = "Scheduled";
            GrdVendor[0, 7] = "Supplied";
            GrdVendor[0, 8] = "Rejected";
            GrdVendor[0, 9] = "Shortage";
            GrdVendor[0, 10] = "Reason for NC";
            GrdVendor[0, 11] = "Rejection in PPM ";
            GrdVendor[0, 12] = "Field Return (5 %)";
            GrdVendor[0, 13] = "Quality Rating (45 %)";
            GrdVendor[0, 14] = "Premium Frieght (5 %)";
            GrdVendor[0, 15] = "Delivery Rating (45 %)";
            GrdVendor[0, 16] = "Overall Rating (100%)";
     


            CellStyle cs = GrdVendor.Styles.Add("First");
            cs.Font = new Font(GrdVendor.Font, FontStyle.Bold);
            //GrdVendor.Rows[0].Style = cs;
            //GrdVendor.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdVendor.Rows = GrdVendor.Rows + 1;
                    GrdVendor[GrdVendor.Rows - 1, 0] = i + 1;
                    GrdVendor[GrdVendor.Rows - 1, 1] = dt.Rows[i]["SupCode"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 2] = dt.Rows[i]["PartyName"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 3] = dt.Rows[i]["ItemCode"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 4] = dt.Rows[i]["CustomerPartNo"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 5] = dt.Rows[i]["ItemName"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 6] = dt.Rows[i]["Scheduled"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 7] = dt.Rows[i]["Supplied"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 8] = dt.Rows[i]["RejQty"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 9] = dt.Rows[i]["Shortage"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 10] = "";
                    GrdVendor[GrdVendor.Rows - 1, 11] = dt.Rows[i]["RejPPM"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 12] = dt.Rows[i]["FieldReturn"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 13] = dt.Rows[i]["QualityRating"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 14] = dt.Rows[i]["Premiumfrieght"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 15] = dt.Rows[i]["DeliveringRating"].ToString();
                    GrdVendor[GrdVendor.Rows - 1, 16] = dt.Rows[i]["overallrating"].ToString();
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

                        string str = "  Select distinct b.SupCode, c.PartyName  from Tbl_POSupSchedule a,Tbl_POSupplierHd b,tbl_vendorhd c where a.PoNo=b.Pono and  b.SupCode=c.PartyCode  and CONVERT(VARCHAR(3),DATENAME(month, ScheduleDate),100)='" + cmbmonth.Text + "' ";
                                if (txtItemcode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + txtItemcode.Text + "'";
                                }
                                SW.SWComSearch(str, "Supplier", "b.SupCode", "c.PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;

                    case "Item":

                        string str1 = " Select distinct a.ItemCode, c.Itemname  from Tbl_POSupSchedule a,Tbl_POSupplierHd b,tbl_itemhd c where a.PoNo=b.Pono and  a.Itemcode=c.Itemcode and CONVERT(VARCHAR(3),DATENAME(month, ScheduleDate),100)='" + cmbmonth.Text + "' ";
                        if (TxtPartyCode.Text != "")
                        {
                            str1 = str1 + " " + "and" + " " + "b.SupCode=" + "'" + TxtPartyCode.Text + "'";
                        }
                        SW.SWComSearch(str1, "Item", "a.ItemCode", "c.Itemname", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
                            TxtPartyCode.Text = FrmView.listvar;
                            TxtPartyName.Text = FrmView.ListSubVar;   
                        break;
                    case "Item":
                            txtItemcode.Text = FrmView.listvar;
                            txtItemName.Text = FrmView.ListSubVar;                    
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
            if (cmbmonth.Text != "")
            {
                dt = BL.SelectQualityRating(TxtPartyCode.Text, txtItemcode.Text, cmbmonth.Text, "fill");
                if (dt.Rows.Count > 0)
                {
                    gridfill();

                }
                else
                {
                    MessageBox.Show("No Record Found");
                }
            }
            else
            {
                MessageBox.Show("please choose month");
            }
          
        }

        private void Btnrefresh_Click(object sender, EventArgs e)
        {
            
            GrdVendor.Rows = 1;
            TxtPartyCode.Text = "";
            TxtPartyName.Text = "";
            txtItemcode.Text = "";
            txtItemName.Text = ""; 

        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
           
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    GrdVendor.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                }
               
        }

      

        private void TxtPartyCode_DoubleClick(object sender, EventArgs e)
        {

            if (cmbmonth.Text != "")
            {
                Callsearch("Supplier");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityRatingRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Please Choose month");
                return;
            }
        }

        private void TxtPartyCode_Enter(object sender, EventArgs e)
        {
            lblhelp.Visible = true;
        }

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (cmbmonth.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityRatingRpt");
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
            {
                MessageBox.Show("Please Choose month");
                return;
            }
            
        }

        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (cmbmonth.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityRatingRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
            {
                MessageBox.Show("Please Choose month");
                return;
            }

        }

        private void TxtPartyCode_Leave(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void FrmVendorReport_Load(object sender, EventArgs e)
        {

        }

        private void txtItemcode_DoubleClick(object sender, EventArgs e)
        {
            if (cmbmonth.Text != "")
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityRatingRpt");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("Please Choose month");
                return;
            }
        }

        private void txtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            if (cmbmonth.Text != "")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityRatingRpt");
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
            {
                MessageBox.Show("Please Choose month");
                return;
            }
        }

        private void txtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (cmbmonth.Text != "")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "QualityRatingRpt");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            else
            {
                MessageBox.Show("Please Choose month");
                return;
            }
        }
    }
}
