//using System;
//using System.Collections.Generic;
//using System.ComponentModel;
//using System.Data;
//using System.Drawing;
//using System.Linq;
//using System.Text;
//using System.Data.SqlClient;
//using System.Windows.Forms;
//using System.Data.OleDb;
//using C1.Win.C1FlexGrid;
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
    public partial class FrmInvoiceJobcardtrackRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        private iTextSharp.text.Rectangle pageSize;
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCLBUTTONDBLCLK)
            {
                m.Result = IntPtr.Zero;
                return;
            }
            else if (m.Msg == WM_SYSCOMMAND)
            {
                int command = m.WParam.ToInt32() & 0xfff0;
                if (command == SC_MOVE)
                    return;
            }
            base.WndProc(ref m);
        }
        public FrmInvoiceJobcardtrackRpt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }


        private void FrmProductionEntryRpt_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(GrdProdEntry);
                GrdProdEntry.Rows.Count = 1;
                CmbExport.Text = "Excel";
                GrdProdEntry.Rows.Count = 1;
                TxtSLocationCode.Focus();
                Emt();
                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}
                //if (TxtSLocationCode.Text == "")
                //{
                //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtSLocationCode, TxtSLocationCode);
                //}
                //TxtSLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_Location", "MainLoc", "1");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            
        }

        private void FrmProductionEntryRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                //e.Cancel = true;
                //SW.SWCallSave(this, "EXIT");
                //SW.SWFormButtonStatus(this, "Exit");
                e.Cancel = true;
                DialogResult result;
                result = MessageBox.Show("Do you want to Exit?", "", MessageBoxButtons.YesNo);
                if (result == DialogResult.Yes)
                {
                    this.Hide();
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }  

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {

                    case "InvoiceNo":

                        if (CmbType.Text == "Invoicewise")
                        {
                            SW.SWComSearch("select distinct a.invoiceNo,c.InvoiceDate,b.PartCode,b.PartName from Tbl_InvoiceJobCard a,Tbl_InvoiceDt1 b,Tbl_invoiceHd1 c where a.InvoiceNo=b.InvoiceNo and a.invoiceNo=c.invoiceNo and a.Partcode=b.PartCode", "InvoiceNo", "a.invoiceNo", "c.InvoiceDate", this, "where", "Invoice No", "Invoice Date", "Asc", "b.Partcode", "Part Code", "b.Partname", "Part Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCardNo":
                        if (CmbType.Text == "Invoicewise")
                        {
                            SW.SWComSearch(" select distinct a.jobcardno from Tbl_HeatNoTrackRpt a, Tbl_ItemHd b,ViwItemAllDetails c where a.FGItemCode=b.ItemCode and a.ItemCode=c.ItemCode ", "JobCardNo", "a.jobcardno", "", this, "where", "Jobcard No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (CmbType.Text == "JobCardwise")
                        {
                            SW.SWComSearch(" select distinct jobcardno,JobCardDate from tbl_jobcardtrackingnew a where 1=1 ", "JobCardNo", "jobcardno", "JobCardDate", this, "where", "Jobcard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                   
                    case "InvoiceNo":
                   
                        TxtSPartNo.Text = FrmView.listvar;
                        TxtItemcode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        label1.Text = "Invoice Qty";
                        txtQty.Text = SW.SWGet_NameTwo("Qty", "Tbl_invoiceDt1", "InvoiceNo", FrmView.listvar, "PartCode", FrmView.ListSubVar1);
                        break;


                    case "Location":
                        TxtSLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                      //TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "JobCardNo":
                        TxtJobCardNo.Text = FrmView.listvar;
                        if (CmbType.Text == "JobCardwise")
                        {
                            label1.Text = "JobCard Qty";
                            txtQty.Text = SW.SWGet_Name("JobCardQty", "Tbl_JobCard", "JobCardNo", FrmView.listvar);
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


        private void TxtSLocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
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

        private void TxtSLocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSLocation_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp4.Visible = false;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_Enter(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("JobCardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCardNo_Leave(object sender, EventArgs e)
        {
            try
            {
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_Enter(object sender, EventArgs e)
        {
            try
            {
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Employee");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEmployee_Leave(object sender, EventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    Callsearch("InvoiceNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_Enter(object sender, EventArgs e)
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

        private void TxtSPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InvoiceNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InvoiceNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_Leave(object sender, EventArgs e)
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
           
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
          
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
          
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
           
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
           
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (CmbExport.Text == "Excel")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {

                    GrdProdEntry.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);

                }
            }
           
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
       
            TxtSPartNo.Clear();
            TxtSLocationCode.Clear();
            TxtLocationName.Clear();
            TxtJobCardNo.Clear();
            progressBar1.Visible = false;
           
            GrdProdEntry.Rows.Count = 1;
            CmbExport.Text = "Excel";
            label1.Text = "Invoice Qty";
            txtQty.Clear();
            CmbType.SelectedIndex = -1;
            TxtItemcode.Clear();
            TxtItemName.Clear();
            if (TxtSLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtSLocationCode, TxtSLocationCode);
            }
           // filter();            
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (CmbType.Text != "")
            {
                if (CmbType.Text == "Invoicewise")
                {
                    if (TxtSLocationCode.Text != "")
                    {
                        if (TxtSPartNo.Text != "")
                        {
                            Emt();
                            LoadReport(TxtSLocationCode.Text);
                        }
                        else
                        {
                            MessageBox.Show("Please Choose Invoice No");
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please Choose Location");
                        return;
                    }
                }
                else if (CmbType.Text == "JobCardwise")
                {
                    if (TxtJobCardNo.Text != "")
                    {
                        LoadReport1();
                    }
                    else
                    {
                        MessageBox.Show("Please Choose any JobCard");
                        return;
                    }
                }
            }
            else
            {
                MessageBox.Show("Please Choose Type");
                return;
            }
            //filter();
        }

        public void LoadReport(string LocationCode)
        {
            try
            {
                GrdProdEntry.Cols.Count= 15;
                GrdProdEntry.Rows.Count= 1;
                DataTable dt = new DataTable();           
                //if (TxtSLocationCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtSLocationCode.Focus();
                //    return;
                //}
                //if (TxtSLocationCode.Text != "")
                //{

                    progressBar1.Value = 1;
                    progressBar1.Maximum = 100;
                    //progressBar1.Visible = true;
                    progressBar1.PerformStep();
                    GrdProdEntry.AllowMerging = AllowMergingEnum.Free;
                    //  GrdProdEntry.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Custom;
                    progressBar1.Value = 15;
                    progressBar1.CreateGraphics().DrawString(15 + "%", new Font("Bodoni MT", (float)10, FontStyle.Regular), Brushes.Black, new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
                    dt = BL.SelectInvJobTrack(TxtSLocationCode.Text, TxtItemcode.Text, TxtSPartNo.Text, "BtnProcess", TxtJobCardNo.Text);
                    if (dt.Rows.Count > 0)
                    {
                        GrdProdEntry[0, 0] = "Sl No";
                        GrdProdEntry[0, 1] = "FGItem code";
                        GrdProdEntry[0, 2] = "FGItem Name";
                        GrdProdEntry[0, 3] = "Invoice Qty";                      
                        GrdProdEntry[0, 4] = "Jobcard No";
                        GrdProdEntry[0, 5] = "Jobcard Qty";
                        GrdProdEntry[0, 6] = "Item Code";
                        GrdProdEntry[0, 7] = "Item Name";
                        GrdProdEntry[0, 8] = "Issue No";
                        GrdProdEntry[0, 9] = "Issue Qty";
                        GrdProdEntry[0, 10] = "Grn No";
                        GrdProdEntry[0, 11] = "Grn Qty";
                        GrdProdEntry[0, 12] = "Inspection No";
                        GrdProdEntry[0, 13] = "Inspection Qty";
                        GrdProdEntry[0, 14] = "Heat No";
                                 
                        progressBar1.Maximum = dt.Rows.Count;
                        for (int i = 1; i <= dt.Rows.Count; i++)
                        {
                            GrdProdEntry.Rows.Add();

                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 4] = dt.Rows[i - 1]["JobcardNo"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 1] = dt.Rows[i - 1]["FGItemCode"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 2] = dt.Rows[i - 1]["FGItemName"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 3] = dt.Rows[i - 1]["InvoiceQty"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 5] = SW.SWGet_NameTwo("jobcardQty", "Tbl_JobCard", "JobCardNo", dt.Rows[i - 1]["JobcardNo"].ToString(), "itemCode", dt.Rows[i - 1]["FGItemCode"].ToString());
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 6] = dt.Rows[i - 1]["ItemCode"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 7] = dt.Rows[i - 1]["ItemName"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 8] = dt.Rows[i - 1]["IssueNo"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 9] = dt.Rows[i - 1]["IssueQty"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 10] = dt.Rows[i - 1]["Grnno"].ToString();
                            GrdProdEntry[GrdProdEntry.Rows.Count - 1, 11] = SW.SWGet_NameTwo("ReceivedQty", "Tbl_SupgrnDt", "GrnNo", dt.Rows[i - 1]["Grnno"].ToString(), "itemCode", dt.Rows[i - 1]["ItemCode"].ToString());

                            DataTable dtM = BL.SelectInvJobTrack(dt.Rows[i - 1]["Grnno"].ToString(), dt.Rows[i - 1]["ItemCode"].ToString(), "", "Inspection","");

                            if (dtM.Rows.Count > 0)
                            {
                                for (int M = 0; M <= dtM.Rows.Count-1; M++)
                                {
                                    if (M != 0)
                                    {
                                        GrdProdEntry.Rows.Add();
                                    }
                                    GrdProdEntry[GrdProdEntry.Rows.Count - 1, 12] = dtM.Rows[M]["InspNo"].ToString();
                                    GrdProdEntry[GrdProdEntry.Rows.Count - 1, 13] = SW.SWGet_Name("InspectionQty", "Tbl_Suppinsphd", "InspNo", dtM.Rows[M]["InspNo"].ToString());
                                    //GrdProdEntry[GrdProdEntry.Rows.Count - 1, 14] = dtM.Rows[M]["HeatNo"].ToString();
                                }
                            }

                            progressBar1.Value = i;
                        }



                        //for (int c = 1; c < GrdProdEntry.Rows.Count - 1; c++)
                        //{
                        //    GrdProdEntry.Rows[c].AllowMerging = true;
                            
                        //}
                    //GrdProdEntry.Cols[12].AllowMerging = true;
                        GrdProdEntry.Cols[1].AllowMerging = true;
                        GrdProdEntry.Cols[2].AllowMerging = true;
                        GrdProdEntry.Cols[3].AllowMerging = true;
                        GrdProdEntry.Cols[4].AllowMerging = true;
                        GrdProdEntry.Cols[5].AllowMerging = true;
                        GrdProdEntry.Cols[6].AllowMerging = true;
                                 GrdProdEntry.Cols[7].AllowMerging = true;
                                 GrdProdEntry.Cols[8].AllowMerging = true;
                                 GrdProdEntry.Cols[9].AllowMerging = true;
                                 GrdProdEntry.Cols[10].AllowMerging = true;
                                 GrdProdEntry.Cols[11].AllowMerging = true;
                                 GrdProdEntry.Cols[12].AllowMerging = true;
                                 GrdProdEntry.Cols[13].AllowMerging = true;
                                 GrdProdEntry.Cols[14].AllowMerging = true;

                                 GrdProdEntry.Cols[8].Visible = false;
                                 GrdProdEntry.Cols[9].Visible = false;
                        //GrdProdEntry.SubtotalPosition = SubtotalPositionEnum.BelowData;
                        //GrdProdEntry.Subtotal(AggregateEnum.Sum, 1, -1, 12, "Accept Qty");
                        //GrdProdEntry.Subtotal(AggregateEnum.Sum, 1, -1, 11, "Production Qty");                                          
                        GrdProdEntry.AutoSizeCols();
                        //GrdProdEntry.Cols[11].AllowMerging = true;

                        //GrdProdEntry.Cols[12].AllowMerging = true;
                        SW.SWRowHeaderNocomp(GrdProdEntry);
                        progressBar1.Visible = false;
                    }
                   
                //}
                
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadReport1()
        {
            try
            {
                GrdProdEntry.Cols.Count = 11;
                GrdProdEntry.Rows.Count = 1;
                DataTable dt = new DataTable();
                progressBar1.Value = 1;
                progressBar1.Maximum = 100;
                progressBar1.PerformStep();
                GrdProdEntry.AllowMerging = AllowMergingEnum.Free;
                progressBar1.Value = 15;
                progressBar1.CreateGraphics().DrawString(15 + "%", new Font("Bodoni MT", (float)10, FontStyle.Regular), Brushes.Black, new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
                dt = BL.SelectInvJobTrack(TxtSLocationCode.Text, TxtItemcode.Text, TxtSPartNo.Text, "BtnProcess1", TxtJobCardNo.Text);
                if (dt.Rows.Count > 0)
                {
                    GrdProdEntry[0, 0] = "Sl No";
                    GrdProdEntry[0, 1] = "FGItem code";
                    GrdProdEntry[0, 2] = "FGItem Name";
                    GrdProdEntry[0, 3] = "Jobcard No";
                    GrdProdEntry[0, 4] = "Jobcard Qty";
                    GrdProdEntry[0, 5] = "Item Code";
                    GrdProdEntry[0, 6] = "Item Name";
                    GrdProdEntry[0, 7] = "Grn No";
                    GrdProdEntry[0, 8] = "Grn Qty";
                    GrdProdEntry[0, 9] = "Inspection No";
                    GrdProdEntry[0, 10] = "Inspection Qty";
                  

                    progressBar1.Maximum = dt.Rows.Count;
                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdProdEntry.Rows.Add();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 1] = dt.Rows[i - 1]["ItemCode"].ToString();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 2] = dt.Rows[i - 1]["ItemName"].ToString();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 3] = dt.Rows[i - 1]["JobcardNo"].ToString();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 4] = SW.SWGet_NameTwo("JobCardQty", "Tbl_JobCard", "JobCardNo", dt.Rows[i - 1]["JobcardNo"].ToString(), "ItemCode", dt.Rows[i - 1]["ItemCode"].ToString());
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 5] = dt.Rows[i - 1]["MaterialCode"].ToString();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 6] = dt.Rows[i - 1]["MaterialName"].ToString();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 7] = dt.Rows[i - 1]["GrnNo"].ToString();
                        GrdProdEntry[GrdProdEntry.Rows.Count - 1, 8] = SW.SWGet_NameTwo("ReceivedQty", "Tbl_SupgrnDt", "GrnNo", dt.Rows[i - 1]["Grnno"].ToString(), "ItemCode", dt.Rows[i - 1]["MaterialCode"].ToString());

                        DataTable dtM = BL.SelectInvJobTrack(dt.Rows[i - 1]["Grnno"].ToString(), dt.Rows[i - 1]["MaterialCode"].ToString(), "", "Inspection", "");

                        if (dtM.Rows.Count > 0)
                        {
                            for (int M = 0; M <= dtM.Rows.Count - 1; M++)
                            {
                                if (M != 0)
                                {
                                    GrdProdEntry.Rows.Add();
                                }
                                GrdProdEntry[GrdProdEntry.Rows.Count - 1, 9] = dtM.Rows[M]["InspNo"].ToString();
                                GrdProdEntry[GrdProdEntry.Rows.Count - 1, 10] = SW.SWGet_Name("InspectionQty", "Tbl_Suppinsphd", "InspNo", dtM.Rows[M]["InspNo"].ToString());
                               
                            }
                        }
                        progressBar1.Value = i;
                    }

                    GrdProdEntry.Cols[1].AllowMerging = true;
                    GrdProdEntry.Cols[2].AllowMerging = true;
                    GrdProdEntry.Cols[3].AllowMerging = true;
                    GrdProdEntry.Cols[4].AllowMerging = true;
                    GrdProdEntry.Cols[5].AllowMerging = true;
                    GrdProdEntry.Cols[6].AllowMerging = true;
                    GrdProdEntry.Cols[7].AllowMerging = true;
                    GrdProdEntry.Cols[8].AllowMerging = true;
                    GrdProdEntry.Cols[9].AllowMerging = true;
                    GrdProdEntry.Cols[10].AllowMerging = true;
                    GrdProdEntry.Cols[8].Visible = true;
                    GrdProdEntry.Cols[9].Visible = true;
                    GrdProdEntry.Cols[10].Visible = true;
                   
                    GrdProdEntry.AutoSizeCols();
                    SW.SWRowHeaderNocomp(GrdProdEntry);
                    progressBar1.Visible = false;
                }

            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void Emt()
        {
            
            if (TxtSLocationCode.Text == "Press F1 For Choose")
            {
                TxtSLocationCode.Text = "";
            }
          
            if (TxtSPartNo.Text == "Press F1 For Choose")
            {
                TxtSPartNo.Text = "";
            }
        }

        private void progressBar1_Click(object sender, EventArgs e)
        {

        }

        private void GrdProdEntry_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdProdEntry);
        }

        private void CmbExport_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdProdEntry.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdProdEntry.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void FrmProductionEntryRpt_FormClosed(object sender, FormClosedEventArgs e)
        {

        }

        private void TxtSRetItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    Callsearch("ReturnItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRetItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ReturnItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }

                else if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ReturnItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionEntry");
                    FrmV.Show(this);
                    e.Handled = true;

                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSRetItemCode_Leave(object sender, EventArgs e)
        {
            try
            {
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    if (CmbType.Text == "Invoicewise")
                    {
                        if (TxtSPartNo.Text != "")
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please select Invoice No", SW.strCompanyName);
                            TxtSPartNo.Focus();
                        }
                    }
                    else
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (TxtSLocationCode.Text != "")
                    {
                        if (CmbType.Text == "Invoicewise")
                        {
                            if (TxtSPartNo.Text != "")
                            {
                                Callsearch("JobCardNo");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                                FrmV.Show(this);
                            }
                            else
                            {
                                MessageBox.Show("Please select Invoice No", SW.strCompanyName);
                                TxtSPartNo.Focus();
                            }
                        }
                        else
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.Handled = true;
                        TxtJobCardNo.Clear();
                        MessageBox.Show("Select Location Code", SW.strCompanyName);
                        TxtSLocationCode.Focus();
                    }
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

        private void TxtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocationCode.Text != "")
                {
                    if (CmbType.Text == "Invoicewise")
                    {
                        if (TxtSPartNo.Text != "")
                        {
                            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                            {
                                Callsearch("JobCardNo");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                                FrmV.Show(this);
                                e.Handled = true;

                            }
                            TxtJobCardNo.Clear();
                        }
                        else
                        {
                            MessageBox.Show("Please select Invoice No", SW.strCompanyName);
                            TxtSPartNo.Focus();
                        }
                    }
                    else
                    {
                        if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "InvoiceJobTrack");
                            FrmV.Show(this);
                            e.Handled = true;

                        }
                        TxtJobCardNo.Clear();
                    }
                }
                else
                {
                    e.Handled = true;
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                    TxtSLocationCode.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdProdEntry.Rows.Count = 1;
            TxtJobCardNo.Clear();
            TxtSLocationCode.Clear();
            TxtLocationName.Clear();
            TxtSPartNo.Clear();
            TxtItemcode.Clear();
            TxtItemName.Clear();
            txtQty.Clear();
            if (CmbType.Text == "Invoicewise")
            {
                label2.Visible = true;
                TxtSPartNo.Visible = true;
                TxtItemcode.Visible = true;
                TxtItemName.Visible = true;
            }
            else if (CmbType.Text == "JobCardwise")
            {
                label2.Visible = false;
                TxtSPartNo.Visible = false;
                TxtItemcode.Visible = false;
                TxtItemName.Visible = false;
            }


        }
       

    }
}
