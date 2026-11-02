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
using System.Web.Caching;

namespace SWOT_MFG
{
    public partial class FrmQualityratingforVendorRams : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataTable dtcache = new DataTable();


        public FrmQualityratingforVendorRams()
        {
            InitializeComponent();
        }

        private void FrmTrialBalance_Load(object sender, EventArgs e)
        {
           TxtAccountYear.Text = SW.AccountYear();
           TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
           TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
           {
               TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
              
           }
           if (TxtLocationCode.Text == "")
           {
               SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
           }
         
        }

        public void RowHeaderNoComp1(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if (GV.Rows.Count != 0)
            {
                for (int y = 0; y < GV.Rows.Count - 5; y++)
                {
                    GV[y + 5, 0] = "" + Convert.ToString(y + 1) + "";
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":

                        if (TxtLocationCode.Text == "")
                        {
                            MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                            TxtLocationCode.Focus();
                        }
                        if (CmbPartyType.Text == "")
                        {
                            MessageBox.Show("Select The PartyType", SW.strCompanyName);
                            CmbPartyType.Focus();
                        }
                        if (CmbPartyType.Text == "Supplier")
                        {
                            if (TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("select distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and (b.Partytype='Supplier' or b.Partytype='Both') and a.LocationCode ='" + TxtLocationCode.Text + "' and a.ItemCode ='" + TxtItemCode.Text + "'", "Supplier", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.SuppCode,b.PartyName from TBL_SUPPINSPHD a,Tbl_VendorHd b where a.SuppCode=b.PartyCode and (b.Partytype='Supplier' or b.Partytype='Both') and a.LocationCode ='" + TxtLocationCode.Text + "'", "Supplier", "a.SuppCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (TxtItemCode.Text != "")
                            {
                                SW.SWComSearch("select distinct a.SCCode,b.PartyName from Tbl_SCInspHD a,Tbl_VendorHd b where a.SCCode=b.PartyCode and (b.Partytype='SubContractor' or b.Partytype='Both') and a.LocationCode ='" + TxtLocationCode.Text + "' and a.ProdCode ='" + TxtItemCode.Text + "'", "Supplier", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.SCCode,b.PartyName from Tbl_SCInspHD a,Tbl_VendorHd b where a.SCCode=b.PartyCode and (b.Partytype='SubContractor' or b.Partytype='Both') and a.LocationCode ='" + TxtLocationCode.Text + "'", "Supplier", "a.SCCode", "b.PartyName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case "ItemCode":
                        if (TxtLocationCode.Text == "")
                        {
                            MessageBox.Show("Location Code Should Not Be Empty", SW.strCompanyName);
                            TxtLocationCode.Focus();
                        }
                        if (CmbPartyType.Text == "")
                        {
                            MessageBox.Show("Select The PartyType", SW.strCompanyName);
                            CmbPartyType.Focus();
                        }
                        if (CmbPartyType.Text == "Supplier")
                        {
                            if (TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_SUPPINSPHD a,Tbl_Itemhd b where a.ItemCode=b.ItemCode and a.LocationCode ='" + TxtLocationCode.Text + "' and a.SuppCode ='" + TxtSuppCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from TBL_SUPPINSPHD a,Tbl_Itemhd b where a.ItemCode=b.ItemCode and a.LocationCode ='" + TxtLocationCode.Text + "'", "ItemCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            if (TxtSuppCode.Text != "")
                            {
                                SW.SWComSearch("select distinct a.ProdCode,b.ItemName,b.CustomerPartNo from Tbl_SCInspHD a,Tbl_Itemhd b where a.ProdCode=b.ItemCode and a.LocationCode ='" + TxtLocationCode.Text + "' and a.SCCode ='" + TxtSuppCode.Text + "'", "ItemCode", "a.ProdCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct a.ProdCode,b.ItemName,b.CustomerPartNo from Tbl_SCInspHD a,Tbl_Itemhd b where a.ProdCode=b.ItemCode and a.LocationCode ='" + TxtLocationCode.Text + "'", "ItemCode", "a.ProdCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "Supplier":
                        TxtSuppCode.Text = FrmView.listvar;
                        TxtSuppName.Text = FrmView.ListSubVar;
                        break;

                    case "ItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;

                }

                dtcache.Rows.Clear();
                GrdQuality.Rows.Count = 4;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        


        private void FrmTrialBalance_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    //SqlConnection con = SW.SwotConnection();
                    //con.Open();
                    //SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    //SqlDataReader TheReader = cmd.ExecuteReader();
                    //TheReader.Close();
                    //con.Close();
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

        private void FrmTrialBalance_KeyPress(object sender, KeyPressEventArgs e)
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
                    GrdQuality.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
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
            FillCategory();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            dtcache.Rows.Clear();
            GrdQuality.Rows.Count = 4;
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtSuppCode.Clear();
            TxtSuppName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            CmbPartyType.SelectedIndex = 0;
            TxtAccountYear.Text = SW.AccountYear();
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
            {
                TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
            }

            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdQuality.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdQuality.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp1.Visible = false;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        

        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The EmployeeCode", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Enter(object sender, EventArgs e)
        {
            try
            {
                lblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_Leave(object sender, EventArgs e)
        {
            try
            {
                lblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The EmployeeCode", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The LocationCode", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text),"From Date") == false)
                    {
                        TxtTo.Text = "";
                        TxtTo.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdQuality_KeyDown(object sender, KeyEventArgs e)
        {
            //String ItemCode = "";
            //ItemCode = Convert.ToString(GrdQuality[Convert.ToInt16(GrdQuality.Row.ToString()), 0]);
            //if (e.KeyCode == Keys.Enter)
            //{
            //    if (!string.IsNullOrEmpty(ItemCode))
            //    {
            //        if (Count == 0)
            //        {
            //            Count++;
            //            FillCountBasedData();
            //        }
            //    }
            //}
            //else if (e.KeyCode == Keys.Escape)
            //{
            //    if(GrdQuality.Rows.Count > 4)
            //    //if (!string.IsNullOrEmpty(Convert.ToString(GrdMovementAnalysis[Convert.ToInt16(GrdMovementAnalysis.Row.ToString()), 0])))
            //    {
            //        if (Count > 0)
            //        {
            //            Count--;
            //            FillCountBasedData();
            //        }
            //        if (Count == 0)
            //        {
            //            FillCategory();
            //        }
            //    }
            //}
        }

        private void FillCountBasedData()
        {
            dt = BL.SelectQualityRating(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy"), Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy"), TxtAccountYear.Text, TxtLocationCode.Text, TxtSuppCode.Text, "GRNDATA", Convert.ToString(GrdQuality[Convert.ToInt16(GrdQuality.Row.ToString()), 2]));
            if (dt.Rows.Count > 0)
            {
                //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                GrdQuality.Rows.Count = 4;
                GrdQuality.Rows.Fixed = 4;
                GrdQuality.Cols.Count = 14;
                // allow merging (that's the whole point)

                //set merging, dragging and freezing permissions
                GrdQuality.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdQuality.AllowDragging = AllowDraggingEnum.Both;
                GrdQuality.AllowFreezing = AllowFreezingEnum.Both;

                GrdQuality.Cols[1].Visible = true;
                for (int i = 0; i < GrdQuality.Cols.Count; i++)
                    GrdQuality[0, i] = "Maya Appliance Pvt Ltd  " + SW.AccountYear().ToString();
                for (int i = 0; i < GrdQuality.Cols.Count; i++)
                    GrdQuality[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy");

                GrdQuality[2, 0] = "";
                GrdQuality[2, 5] = "QUALITY ASPECT";
                GrdQuality[2, 6] = "QUALITY ASPECT";
                GrdQuality[2, 7] = "QUALITY ASPECT";
                GrdQuality[2, 8] = "QUALITY ASPECT";
                GrdQuality[2, 9] = "QUALITY ASPECT";


                //GrdQuality[2, 9] = "DELIVERY ASPECT";
                GrdQuality[2, 10] = "DELIVERY ASPECT";
                GrdQuality[2, 11] = "DELIVERY ASPECT";
                GrdQuality[2, 12] = "DELIVERY ASPECT";
                GrdQuality[2, 13] = "DELIVERY ASPECT";

                GrdQuality[3, 0] = "SLNo";
                GrdQuality[3, 1] = "GRN No";
                GrdQuality[3, 2] = "Material Code";
                GrdQuality[3, 3] = "Material Name";
                GrdQuality[3, 4] = "UOM";
                GrdQuality[3, 5] = "Recd";
                GrdQuality[3, 6] = "Accep";
                GrdQuality[3, 7] = "Deviation";
                GrdQuality[3, 8] = "RejQty";
                GrdQuality[3, 9] = "Rating";
                GrdQuality[3, 10] = "Schedule";
                GrdQuality[3, 11] = "Recd Qty";
                GrdQuality[3, 12] = "DelayedQty";
                GrdQuality[3, 13] = "Rating";
                //GrdQuality.Cols[0].Width = 200;

                GrdQuality.Rows[0].AllowMerging = true;
                GrdQuality.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdQuality.Rows[1].AllowMerging = true;
                GrdQuality.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdQuality.Rows[2].AllowMerging = true;
                GrdQuality.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                GrdQuality.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                double Delrating = 0.00, Quarating = 0.00, Overall = 0.00;
                for (int i = 0; i < dt.Rows.Count; i++)
                {

                    GrdQuality.Rows.Add();
                    GrdQuality[GrdQuality.Rows.Count - 1, 1] = dt.Rows[i]["GRNNo"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 2] = dt.Rows[i]["ItemCode"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 3] = dt.Rows[i]["ItemName"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 4] = dt.Rows[i]["UOM"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 5] = dt.Rows[i]["GRNQty"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 6] = dt.Rows[i]["AcceptedQty"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 7] = dt.Rows[i]["Deviation"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 8] = dt.Rows[i]["RejQty"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 9] = Convert.ToDouble(dt.Rows[i]["Rating"]);
                    Delrating += Convert.ToDouble(dt.Rows[i]["Rating"]);
                    GrdQuality[GrdQuality.Rows.Count - 1, 10] = dt.Rows[i]["SchQty"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 11] = dt.Rows[i]["ReceivedQty"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 12] = dt.Rows[i]["DelayQty"].ToString();
                    GrdQuality[GrdQuality.Rows.Count - 1, 13] = Math.Round((((Convert.ToDouble(dt.Rows[i]["ReceivedQty"]) - Convert.ToDouble(dt.Rows[i]["DelayQty"]))) / Convert.ToDouble(dt.Rows[i]["SchQty"]) * 100), 2);  //dt.Rows[i]["Rating1"].ToString();
                    Quarating += Convert.ToDouble(GrdQuality[GrdQuality.Rows.Count - 1, 13]);
                }
                RowHeaderNoComp1(GrdQuality);
                GrdQuality.Rows.Add();
                GrdQuality[GrdQuality.Rows.Count - 1, 1] = "Over All Rating";
                GrdQuality[GrdQuality.Rows.Count - 1, 9] =Math.Round(Delrating / dt.Rows.Count);
                GrdQuality[GrdQuality.Rows.Count - 1, 13] =Math.Round(Quarating / dt.Rows.Count);
                GrdQuality.Cols[1].Visible = true;
                GrdQuality.Cols[7].Visible = false;
                GrdQuality.Cols[0].Width = 50;
                GrdQuality.Cols[1].Width = 100;
                GrdQuality.Cols[2].Width = 200;
                GrdQuality.Cols[3].Width = 100;
                GrdQuality.Cols[4].Width = 250;
                GrdQuality.Cols[5].Width = 100;
                GrdQuality.Cols[6].Width = 100;
                GrdQuality.Cols[7].Width = 100;
                GrdQuality.Cols[8].Width = 100;
                GrdQuality.Cols[9].Width = 100;
                GrdQuality.Cols[10].Width = 100;
                GrdQuality.Cols[11].Width = 150;
                GrdQuality.Cols[12].Width = 150;
                GrdQuality.Cols[13].Width = 100;
                GrdQuality.Cols[14].Width = 100;
            }
        }

        private void FillCategory()
        {
            if (CmbPartyType.Text == "")
            {
                MessageBox.Show("Select The PartyType", SW.strCompanyName);
                CmbPartyType.Focus();
            }
            if (CmbPartyType.Text == "Supplier")
            {

                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    this.GrdQuality.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    dt = BL.SelectQualityRatingRams(TxtFrom.Text, TxtTo.Text, TxtAccountYear.Text, TxtLocationCode.Text, TxtSuppCode.Text, "BtnProcess", TxtItemCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                        GrdQuality.Rows.Count = 5;
                        GrdQuality.Rows.Fixed = 5;
                        GrdQuality.Cols.Count = 23;
                        // allow merging (that's the whole point)

                        //set merging, dragging and freezing permissions
                        GrdQuality.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdQuality.AllowDragging = AllowDraggingEnum.Both;
                        GrdQuality.AllowFreezing = AllowFreezingEnum.Both;

                        GrdQuality.Cols[1].Visible = false;
                        for (int i = 0; i < GrdQuality.Cols.Count; i++)
                            GrdQuality[0, i] = SW.strCompanyName + SW.AccountYear().ToString();
                        for (int i = 0; i < GrdQuality.Cols.Count; i++)
                            GrdQuality[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy");
                        for (int i = 0; i < GrdQuality.Cols.Count; i++)
                            GrdQuality[2, i] = TxtSuppName.Text;

                        GrdQuality[3, 1] = "";
                        GrdQuality[3, 2] = "";
                        GrdQuality[3, 3] = "";
                        GrdQuality[3, 4] = "";

                        GrdQuality[3, 5] = "QUALITY RATING";
                        GrdQuality[3, 6] = "QUALITY RATING";
                        GrdQuality[3, 7] = "QUALITY RATING";
                        GrdQuality[3, 8] = "QUALITY RATING";
                        GrdQuality[3, 9] = "QUALITY RATING";
                        GrdQuality[3, 10] = "QUALITY RATING";
                        GrdQuality[3, 11] = "QUALITY RATING";
                        GrdQuality[3, 12] = "QUALITY RATING";
                        GrdQuality[3, 13] = "QUALITY RATING";
                        GrdQuality[3, 14] = "QUALITY RATING";
                        GrdQuality[3, 15] = "QUALITY RATING";
                        GrdQuality[3, 16] = "QUALITY RATING";
                        GrdQuality[3, 17] = "QUALITY RATING";
                        GrdQuality[3, 18] = "QUALITY RATING";
                        GrdQuality[3, 19] = "QUALITY RATING";
                        GrdQuality[3, 20] = "Grade";
                        GrdQuality[3, 21] = "Grade";
                        GrdQuality[3, 22] = "Grade";


                        GrdQuality[4, 0] = "SL.No.";
                        GrdQuality[4, 1] = "Supplier Name";
                        GrdQuality[4, 2] = "Grn No";
                        GrdQuality[4, 3] = "Grn Date";
                        GrdQuality[4, 4] = "Inspection No";
                        GrdQuality[4, 5] = "Inspection Date";
                        GrdQuality[4, 6] = "Item Code";
                        GrdQuality[4, 7] = "Customer PartNo";
                        GrdQuality[4, 8] = "Item Name";
                        GrdQuality[4, 9] = "Rate";
                        GrdQuality[4, 10] = "Schedule";
                        GrdQuality[4, 11] = "Schedule Value";
                        GrdQuality[4, 12] = "Received";
                        GrdQuality[4, 13] = "Received Value";
                        GrdQuality[4, 14] = "Accepted";
                        GrdQuality[4, 15] = "Accepted value";
                        GrdQuality[4, 16] = "Rejection";
                        GrdQuality[4, 17] = "Rejection Value";
                        GrdQuality[4, 18] = "UOM";
                        GrdQuality[4, 19] = "Rating";
                        GrdQuality[4, 20] = "A(91-100)";
                        GrdQuality[4, 21] = "B(60 - 90)";
                        GrdQuality[4, 22] = "C(0 - 60)";

                        //GrdQuality.Cols[0].Width = 200;

                        GrdQuality.Rows[0].AllowMerging = true;
                        GrdQuality.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[1].AllowMerging = true;
                        GrdQuality.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[2].AllowMerging = true;
                        GrdQuality.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[3].AllowMerging = true;
                        GrdQuality.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                        double Delrating = 0.00, Quarating = 0.00, Overall = 0.00, Overall1 = 0.00;
                        Double ScheduleQty = 0.00, ReceivedQty = 0.00, AcceptedQty = 0.00, RejQty = 0.00;
                        Double ScheduleValue = 0.00, ReceivedValue = 0.00, AcceptedValue = 0.00, RejValue = 0.00;
                        Double OverallRating = 0.00;
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdQuality.Rows.Add();
                            GrdQuality[GrdQuality.Rows.Count - 1, 1] = dt.Rows[i]["PartyName"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 2] = dt.Rows[i]["GRNNo"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 3] = dt.Rows[i]["GRNDt"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 4] = dt.Rows[i]["InspNo"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 5] = dt.Rows[i]["InspDt"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 7] = Convert.ToString(dt.Rows[i]["CustomerPartNo"]);
                            GrdQuality[GrdQuality.Rows.Count - 1, 8] = dt.Rows[i]["ItemName"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 9] = dt.Rows[i]["Rate"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 10] = dt.Rows[i]["ScheduleQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 11] = dt.Rows[i]["ScheduleValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 12] = dt.Rows[i]["ReceivedQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 13] = dt.Rows[i]["ReceivedValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 14] = dt.Rows[i]["AcceptedQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 15] = dt.Rows[i]["AcceptedValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 16] = dt.Rows[i]["RejQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 17] = dt.Rows[i]["RejValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 18] = dt.Rows[i]["UOM"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 19] = Math.Round((Convert.ToDouble(dt.Rows[i]["AcceptedQty"]) / (Convert.ToDouble(dt.Rows[i]["ReceivedQty"]))) * 100);
                            double EndbitQty = 0.0;
                            EndbitQty = 0.0;
                            EndbitQty = Math.Round((Convert.ToDouble(dt.Rows[i]["AcceptedQty"]) / (Convert.ToDouble(dt.Rows[i]["ReceivedQty"]))) * 100);

                            if (EndbitQty >= 90)
                            {
                                GrdQuality[GrdQuality.Rows.Count - 1, 20] = "A";
                                GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                            }
                            else if (EndbitQty >= 60 && EndbitQty <= 90)
                            {
                                GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 21] = "B";
                                GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                            }
                            else if (EndbitQty >= 0 && EndbitQty <= 60)
                            {
                                GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 22] = "C";
                            }

                            ScheduleQty = ScheduleQty + Convert.ToDouble(dt.Rows[i]["ScheduleQty"].ToString());
                            ReceivedQty = ReceivedQty + Convert.ToDouble(dt.Rows[i]["ReceivedQty"].ToString());
                            AcceptedQty = AcceptedQty + Convert.ToDouble(dt.Rows[i]["AcceptedQty"].ToString());
                            RejQty = RejQty + Convert.ToDouble(dt.Rows[i]["RejQty"].ToString());
                            ScheduleValue = ScheduleValue + Convert.ToDouble(dt.Rows[i]["ScheduleValue"].ToString());
                            ReceivedValue = ReceivedValue + Convert.ToDouble(dt.Rows[i]["ReceivedValue"].ToString());
                            AcceptedValue = AcceptedValue + Convert.ToDouble(dt.Rows[i]["AcceptedValue"].ToString());
                            RejValue = RejValue + Convert.ToDouble(dt.Rows[i]["RejValue"].ToString());
                        }
                        RowHeaderNoComp1(GrdQuality);
                        GrdQuality.Rows.Add();
                        GrdQuality[GrdQuality.Rows.Count - 1, 2] = "Over All Rating";
                        GrdQuality[GrdQuality.Rows.Count - 1, 10] = Math.Round(ScheduleQty,2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 11] = Math.Round(ScheduleValue, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 12] = Math.Round(ReceivedQty,2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 13] = Math.Round(ReceivedValue, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 14] = Math.Round(AcceptedQty,2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 15] = Math.Round(AcceptedValue, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 16] = Math.Round(RejQty, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 17] = Math.Round(RejValue, 2);
                        OverallRating = Math.Round((AcceptedQty / ReceivedQty) * 100);
                        GrdQuality[GrdQuality.Rows.Count - 1, 19] = OverallRating;
                        if (OverallRating >= 90)
                        {
                            GrdQuality[GrdQuality.Rows.Count - 1, 20] = "A";
                            GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                        }

                        else if (OverallRating >= 60 && OverallRating <= 90)
                        {
                            GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 21] = "B";
                            GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                        }
                        else if (OverallRating >= 0 && OverallRating <= 60)
                        {
                            GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 22] = "C";
                        }
                        C1.Win.C1FlexGrid.CellStyle cc = this.GrdQuality.Styles.Add("ColumnColor");
                        cc.BackColor = Color.Pink;
                        this.GrdQuality.Rows[GrdQuality.Rows.Count - 1].Style = this.GrdQuality.Styles["ColumnColor"];
                        GrdQuality.Cols[1].Visible = true;
                        //GrdQuality.Cols[9].Visible = false;
                        //GrdQuality.Cols[13].Visible = false;
                        GrdQuality.Cols[0].Width = 50;
                        GrdQuality.Cols[1].Width = 200;
                        GrdQuality.Cols[2].Width = 150;
                        GrdQuality.Cols[3].Width = 100;
                        GrdQuality.Cols[4].Width = 150;
                        GrdQuality.Cols[5].Width = 100;
                        GrdQuality.Cols[6].Width = 100;
                        GrdQuality.Cols[7].Width = 100;
                        GrdQuality.Cols[8].Width = 150;
                        GrdQuality.Cols[9].Width = 100;
                        GrdQuality.Cols[10].Width = 100;
                        GrdQuality.Cols[11].Width = 100;
                        GrdQuality.Cols[12].Width = 100;
                        GrdQuality.Cols[13].Width = 100;
                        GrdQuality.Cols[14].Width = 100;
                        GrdQuality.Cols[15].Width = 100;
                        GrdQuality.Cols[16].Width = 100;
                        GrdQuality.Cols[17].Width = 100;
                        GrdQuality.Cols[19].Width = 100;
                        GrdQuality.Cols[20].Width = 100;
                        GrdQuality.Cols[21].Width = 100;
                        GrdQuality.Cols[22].Width = 100;

                    }
                }
            }
            else if(CmbPartyType.Text == "Subcontractor")
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    this.GrdQuality.Clear(C1.Win.C1FlexGrid.ClearFlags.Style);
                    dt = BL.SelectQualityRatingRams(TxtFrom.Text, TxtTo.Text, TxtAccountYear.Text, TxtLocationCode.Text, TxtSuppCode.Text, "BtnSCRating",TxtItemCode.Text);
                    if (dt.Rows.Count > 0)
                    {
                        //GrdTrial.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

                        GrdQuality.Rows.Count = 5;
                        GrdQuality.Rows.Fixed = 5;
                        GrdQuality.Cols.Count = 23;
                        // allow merging (that's the whole point)

                        //set merging, dragging and freezing permissions
                        GrdQuality.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdQuality.AllowDragging = AllowDraggingEnum.Both;
                        GrdQuality.AllowFreezing = AllowFreezingEnum.Both;

                        GrdQuality.Cols[1].Visible = false;
                        for (int i = 0; i < GrdQuality.Cols.Count; i++)
                            GrdQuality[0, i] = SW.strCompanyName + SW.AccountYear().ToString();
                        for (int i = 0; i < GrdQuality.Cols.Count; i++)
                            GrdQuality[1, i] = Convert.ToDateTime(TxtFrom.Text).ToString("dd / MMM / yyyy") + " to " + Convert.ToDateTime(TxtTo.Text).ToString("dd/MMM/yyyy");
                        for (int i = 0; i < GrdQuality.Cols.Count; i++)
                            GrdQuality[2, i] = TxtSuppName.Text;

                        GrdQuality[3, 1] = "";
                        GrdQuality[3, 2] = "";
                        GrdQuality[3, 3] = "";
                        GrdQuality[3, 4] = "";


                        GrdQuality[3, 5] = "QUALITY RATING";
                        GrdQuality[3, 6] = "QUALITY RATING";
                        GrdQuality[3, 7] = "QUALITY RATING";
                        GrdQuality[3, 8] = "QUALITY RATING";
                        GrdQuality[3, 9] = "QUALITY RATING";
                        GrdQuality[3, 10] = "QUALITY RATING";
                        GrdQuality[3, 11] = "QUALITY RATING";
                        GrdQuality[3, 12] = "QUALITY RATING";
                        GrdQuality[3, 13] = "QUALITY RATING";
                        GrdQuality[3, 14] = "QUALITY RATING";
                        GrdQuality[3, 15] = "QUALITY RATING";
                        GrdQuality[3, 16] = "QUALITY RATING";
                        GrdQuality[3, 17] = "QUALITY RATING";
                        GrdQuality[3, 18] = "QUALITY RATING";
                        GrdQuality[3, 19] = "QUALITY RATING";
                        GrdQuality[3, 20] = "Grade";
                        GrdQuality[3, 21] = "Grade";
                        GrdQuality[3, 22] = "Grade";


                        GrdQuality[4, 0] = "SL.No.";
                        GrdQuality[4, 1] = "SubContractor Name";
                        GrdQuality[4, 2] = "Grn No";
                        GrdQuality[4, 3] = "Grn Date";
                        GrdQuality[4, 4] = "Inspection No";
                        GrdQuality[4, 5] = "Inspection Date";
                        GrdQuality[4, 6] = "Item Code";
                        GrdQuality[4, 7] = "Customer PartNo";
                        GrdQuality[4, 8] = "Item Name";
                        GrdQuality[4, 9] = "Rate";
                        GrdQuality[4, 10] = "Schedule";
                        GrdQuality[4, 11] = "Schedule Value";
                        GrdQuality[4, 12] = "Received";
                        GrdQuality[4, 13] = "Received Value";
                        GrdQuality[4, 14] = "Accepted";
                        GrdQuality[4, 15] = "Accepted value";
                        GrdQuality[4, 16] = "Rejection";
                        GrdQuality[4, 17] = "Rejection Value";
                        GrdQuality[4, 18] = "UOM";
                        GrdQuality[4, 19] = "Rating";
                        GrdQuality[4, 20] = "A(91-100)";
                        GrdQuality[4, 21] = "B(60 - 90)";
                        GrdQuality[4, 22] = "C(0 - 60)";

                        //GrdQuality.Cols[0].Width = 200;

                        GrdQuality.Rows[0].AllowMerging = true;
                        GrdQuality.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[1].AllowMerging = true;
                        GrdQuality.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[2].AllowMerging = true;
                        GrdQuality.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[3].AllowMerging = true;
                        GrdQuality.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                        GrdQuality.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

                        double Delrating = 0.00, Quarating = 0.00, Overall = 0.00, Overall1 = 0.00;
                        Double ScheduleQty = 0.00, ReceivedQty = 0.00, AcceptedQty = 0.00, RejQty = 0.00;
                        Double ScheduleValue = 0.00, ReceivedValue = 0.00, AcceptedValue = 0.00, RejValue = 0.00;
                        Double OverallRating = 0.00;

                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdQuality.Rows.Add();
                            GrdQuality[GrdQuality.Rows.Count - 1, 1] = dt.Rows[i]["PartyName"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 2] = dt.Rows[i]["GRNNo"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 3] = dt.Rows[i]["GRNDt"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 4] = dt.Rows[i]["InspNo"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 5] = dt.Rows[i]["InspDt"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 6] = dt.Rows[i]["ItemCode"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 7] = Convert.ToString(dt.Rows[i]["CustomerPartNo"]);
                            GrdQuality[GrdQuality.Rows.Count - 1, 8] = dt.Rows[i]["ItemName"].ToString();
                            GrdQuality[GrdQuality.Rows.Count - 1, 9] = dt.Rows[i]["Rate"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 10] = dt.Rows[i]["ScheduleQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 11] = dt.Rows[i]["ScheduleValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 12] = dt.Rows[i]["ReceivedQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 13] = dt.Rows[i]["ReceivedValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 14] = dt.Rows[i]["AcceptedQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 15] = dt.Rows[i]["AcceptedValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 16] = dt.Rows[i]["RejQty"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 17] = dt.Rows[i]["RejValue"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 18] = dt.Rows[i]["UOM"];
                            GrdQuality[GrdQuality.Rows.Count - 1, 19] = Math.Round((Convert.ToDouble(dt.Rows[i]["AcceptedQty"]) / (Convert.ToDouble(dt.Rows[i]["ReceivedQty"]))) * 100);
                            double EndbitQty = 0.0;
                            EndbitQty = 0.0;
                            EndbitQty = Math.Round((Convert.ToDouble(dt.Rows[i]["AcceptedQty"]) / (Convert.ToDouble(dt.Rows[i]["ReceivedQty"]))) * 100);

                            if (EndbitQty >= 90)
                            {
                                GrdQuality[GrdQuality.Rows.Count - 1, 20] = "A";
                                GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                            }
                            else if (EndbitQty >= 60 && EndbitQty <= 90)
                            {
                                GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 21] = "B";
                                GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                            }
                            else if (EndbitQty >= 0 && EndbitQty <= 60)
                            {
                                GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                                GrdQuality[GrdQuality.Rows.Count - 1, 22] = "C";
                            }

                            ScheduleQty = ScheduleQty + Convert.ToDouble(dt.Rows[i]["ScheduleQty"].ToString());
                            ReceivedQty = ReceivedQty + Convert.ToDouble(dt.Rows[i]["ReceivedQty"].ToString());
                            AcceptedQty = AcceptedQty + Convert.ToDouble(dt.Rows[i]["AcceptedQty"].ToString());
                            RejQty = RejQty + Convert.ToDouble(dt.Rows[i]["RejQty"].ToString());
                            ScheduleValue = ScheduleValue + Convert.ToDouble(dt.Rows[i]["ScheduleValue"].ToString());
                            ReceivedValue = ReceivedValue + Convert.ToDouble(dt.Rows[i]["ReceivedValue"].ToString());
                            AcceptedValue = AcceptedValue + Convert.ToDouble(dt.Rows[i]["AcceptedValue"].ToString());
                            RejValue = RejValue + Convert.ToDouble(dt.Rows[i]["RejValue"].ToString());
                        }
                        RowHeaderNoComp1(GrdQuality);
                        GrdQuality.Rows.Add();
                        GrdQuality[GrdQuality.Rows.Count - 1, 2] = "Over All Rating";
                        GrdQuality[GrdQuality.Rows.Count - 1, 10] = Math.Round(ScheduleQty, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 11] = Math.Round(ScheduleValue, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 12] = Math.Round(ReceivedQty, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 13] = Math.Round(ReceivedValue, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 14] = Math.Round(AcceptedQty, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 15] = Math.Round(AcceptedValue, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 16] = Math.Round(RejQty, 2);
                        GrdQuality[GrdQuality.Rows.Count - 1, 17] = Math.Round(RejValue, 2);
                        OverallRating = Math.Round((AcceptedQty / ReceivedQty) * 100);
                        GrdQuality[GrdQuality.Rows.Count - 1, 19] = OverallRating;
                        if (OverallRating >= 90)
                        {
                            GrdQuality[GrdQuality.Rows.Count - 1, 20] = "A";
                            GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                        }

                        else if (OverallRating >= 60 && OverallRating <= 90)
                        {
                            GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 21] = "B";
                            GrdQuality[GrdQuality.Rows.Count - 1, 22] = "";
                        }
                        else if (OverallRating >= 0 && OverallRating <= 60)
                        {
                            GrdQuality[GrdQuality.Rows.Count - 1, 20] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 21] = "";
                            GrdQuality[GrdQuality.Rows.Count - 1, 22] = "C";
                        }
                        C1.Win.C1FlexGrid.CellStyle cc = this.GrdQuality.Styles.Add("ColumnColor");
                        cc.BackColor = Color.Pink;
                        this.GrdQuality.Rows[GrdQuality.Rows.Count - 1].Style = this.GrdQuality.Styles["ColumnColor"];
                        GrdQuality.Cols[1].Visible = true;
                        GrdQuality.Cols[0].Width = 50;
                        GrdQuality.Cols[1].Width = 200;
                        GrdQuality.Cols[2].Width = 150;
                        GrdQuality.Cols[3].Width = 100;
                        GrdQuality.Cols[4].Width = 150;
                        GrdQuality.Cols[5].Width = 100;
                        GrdQuality.Cols[6].Width = 100;
                        GrdQuality.Cols[7].Width = 100;
                        GrdQuality.Cols[8].Width = 150;
                        GrdQuality.Cols[9].Width = 100;
                        GrdQuality.Cols[10].Width = 100;
                        GrdQuality.Cols[11].Width = 100;
                        GrdQuality.Cols[12].Width = 100;
                        GrdQuality.Cols[13].Width = 100;
                        GrdQuality.Cols[14].Width = 100;
                        GrdQuality.Cols[15].Width = 100;
                        GrdQuality.Cols[16].Width = 100;
                        GrdQuality.Cols[17].Width = 100;
                        GrdQuality.Cols[19].Width = 100;
                        GrdQuality.Cols[20].Width = 100;
                        GrdQuality.Cols[21].Width = 100;
                        GrdQuality.Cols[22].Width = 100;
                    }
                }

            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, TxtFrom);
                    e.Handled = true;
                }
                else
                {
                    e.Handled = true;
                }
            }
            else
            {
                e.Handled = false;
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    SW.SWDate(keyascii, TxtTo);
                    e.Handled = true;
                }
                else
                {
                    e.Handled = true;
                }
            }
            else
            {
                e.Handled = false;
            }
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
           
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                    {
                        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                    }
                }
            }
        }

        private void textBox2_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The EmployeeCode", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox2_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The EmployeeCode", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Select The LocationCode", SW.strCompanyName);
                    TxtLocationCode.Focus();
                }
                else
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmQualityratingforVendorRams");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
