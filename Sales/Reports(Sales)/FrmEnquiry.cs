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
    public partial class FrmEnquiry : Form
    {

        SWOTCommon SW = new SWOTCommon();
        Blayer Bl = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        DataSet ds = new DataSet();
        public FrmEnquiry()
        {
            InitializeComponent();
        }

        private void FrmEnquiry_Load(object sender, EventArgs e)
        {

            //SW.SWRowHeaderNoComp(GrdInv);
            //if (TxtLocationCode.Text == "")
            //{
            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            //}
            //CmbType.SelectedIndex = 0;
            ////lblsaretno.Visible = false;
            //Wo.Visible = true;
            ////GrdInv.RowCount = 2;
            TxtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

        }

        private void FrmEnquiry_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmEnquiry_FormClosing(object sender, FormClosingEventArgs e)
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

        private void button1_Click(object sender, EventArgs e)
        {
           LoadReport1();
        }
        
        public void LoadReport1()
        {
           
                    GrdInv.Cols = 13;
                    GrdInv.Rows = 1;
                    DataTable dtM = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dtM = Bl.SelectEnquiryRptNew(TxtLocationCode.Text, TxtEnquiry.Text, TxtpartNo.Text,  TxtFrom.Text, TxtTo.Text, "btnProcess");
                    if (dtM.Rows.Count > 0)
                    {
                        GrdInv.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdInv.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                        GrdInv.AllowMerging = AllowMergingEnum.RestrictCols;
                        GrdInv.AllowDragging = AllowDraggingEnum.Both;
                        GrdInv.AllowFreezing = AllowFreezingEnum.Both;

                        GrdInv[0, 0] = "Enquiry No";
                        GrdInv[0, 1] = "Enquiry Date";
                        GrdInv[0, 2] = "Customer Code";
                        GrdInv[0, 3] = "Customer Name";
                        GrdInv[0, 4] = "Customer EnquiryNo";
                        GrdInv[0, 5] = "Customer EnquiryDate";
                        GrdInv[0, 6] = "Contact Person";
                        GrdInv[0, 7] = "Enquiry Type";
                        GrdInv[0, 8] = "Quation Status";
                        GrdInv[0, 9] = "Item Code";
                        GrdInv[0, 10] = "Item Name";
                        GrdInv[0, 11] = "Quantity";
                        GrdInv[0, 12] = "uom";
                      

                        //GrdInv.OutlineCol = 0;
                        GrdInv.set_ColWidth(0, 200);
                        GrdInv.set_ColWidth(1, 110);
                        GrdInv.set_ColWidth(2, 150);
                        GrdInv.set_ColWidth(3, 200);
                        GrdInv.set_ColWidth(4, 180);
                        GrdInv.set_ColWidth(5, 110);
                        GrdInv.set_ColWidth(6, 150);
                        GrdInv.set_ColWidth(7, 120);
                        GrdInv.set_ColWidth(8, 110);
                        GrdInv.set_ColWidth(9, 200);
                        GrdInv.set_ColWidth(10, 100);
                        GrdInv.set_ColWidth(11, 100);
                        GrdInv.set_ColWidth(12, 100);
               
                  
                        int j = 0;
                        for (int i = 0; i < dtM.Rows.Count; i++)
                        {
                            GrdInv.Rows = GrdInv.Rows + 1;
                            GrdInv[GrdInv.Rows - 1, 0] = dtM.Rows[i]["EnquiryNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 1] = Convert.ToDateTime(dtM.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 2] = dtM.Rows[i]["CustomerCode"].ToString();
                            GrdInv[GrdInv.Rows - 1, 3] = dtM.Rows[i]["CustomerName"].ToString();
                            GrdInv[GrdInv.Rows - 1, 4] = dtM.Rows[i]["CustEnquiryNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 5] = Convert.ToDateTime(dtM.Rows[i]["CustEnquiryDate"]).ToString("dd/MM/yyyy");
                            GrdInv[GrdInv.Rows - 1, 6] = dtM.Rows[i]["ContactPerson"].ToString();
                            GrdInv[GrdInv.Rows - 1, 7] = dtM.Rows[i]["EnquiryType"].ToString();
                            GrdInv[GrdInv.Rows - 1, 8] = dtM.Rows[i]["QuationStatus"].ToString();
                            GrdInv[GrdInv.Rows - 1, 9] = dtM.Rows[i]["partNo"].ToString();
                            GrdInv[GrdInv.Rows - 1, 10] = dtM.Rows[i]["PartName"];
                            GrdInv[GrdInv.Rows - 1, 11] = dtM.Rows[i]["Quantity"];
                            GrdInv[GrdInv.Rows - 1, 12] = dtM.Rows[i]["uom"];
                   
                          
                            j++;
                        }
                    }

                    //GrdInv.Subtotal(AggregateEnum.Clear);
                    //for (int c = 13; c <= 27; c++)
                    //{
                    //    if (c != 14 && c != 16 && c != 18 && c != 19 && c != 21 && c != 23 && c != 25)
                    //    {
                    //        GrdInv.Subtotal(AggregateEnum.Sum, 1, -1, c, "GrandTotal");
                    //        GrdInv.SubtotalPosition = SubtotalPositionEnum.BelowData;
                    //    }
                    //}
                    //GrdInv.AutoSizeCols();
                    }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiry");
                FrmV.Show(this);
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

                    case "EnquiryNo":
                        TxtEnquiry.Text = FrmView.listvar;
                        break;

                    case "PartNo":
                        TxtpartNo.Text = FrmView.listvar;
                        break;

               }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


   

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
         {

                case "Location":
                    SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "EnquiryNo":
                    SW.SWComSearch("select distinct EnquiryNo,EnquiryDate from Tbl_EnquiryHD", "EnquiryNo", "EnquiryNo", "EnquiryDate", this, "", "Enquiry No", "Enquiry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "PartNo":
                    SW.SWComSearch("select distinct PartNo ,PartName from Tbl_Enquirydt", "PartNo", "PartNo", "PartName", this, "", "Part No", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                }
          }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInv_Click(object sender, EventArgs e)
        {

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            SW.SWCntrlsClear(this);   
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtpartNo.Clear();
            TxtEnquiry.Clear();
            GrdInv.Rows = 0;
            GrdInv.DataSource = null;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }


        }

        private void BtnExport_Click(object sender, EventArgs e)
        {

            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdInv.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            TxtTo.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            if (Convert.ToDateTime(dateTimePicker2.Text) > SW.SWDateNow())
            {
                TxtTo.Text = "";
            }

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiry");
                FrmV.Show(this);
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void TxtEnquiry_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EnquiryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtpartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmEnquiry");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        }
    }

                    
                
            
        
    
    

