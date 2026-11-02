using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class RawMaterialStdPlanningReport : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet AllDATA = new DataSet();
        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow2 = null;
        DataTable DtAllocate1 = new DataTable();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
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

        public RawMaterialStdPlanningReport()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (RbDetailed.Checked == true)
            {
                try
                {
                    DataTable DtProcess = new DataTable();
                    DataTable DtFG = new DataTable();
                    DataTable DtData1 = new DataTable();

                    DataTable DtFG2 = new DataTable();
                    DataTable DtData2 = new DataTable();
                    //if (TxtLocationCode.Text == "")
                    //{
                    //    MessageBox.Show("Location Should Be Must", SW.strCompanyName);
                    //    return;
                    //}
                    if (CmbMonth.Text == "")
                    {
                        MessageBox.Show("Schedule Month Should Be Must", SW.strCompanyName);
                        return;
                    }
                    if (TxtYear.Text == "")
                    {
                        MessageBox.Show("Schedule Year Should Be Must", SW.strCompanyName);
                        return;
                    }

                    DtData = new DataTable();
                    DRow = null;
                    DtAllocate = new DataTable();
                    DtData.Columns.Add(new DataColumn("CostCategory", typeof(String)));

                    for (int i = 0; i < ChkProductList.Items.Count; i++)
                    {
                        if (ChkProductList.GetItemChecked(i))
                        {
                            string str = (string)ChkProductList.Items[i];
                            DRow = DtData.NewRow();
                            DRow["CostCategory"] = SW.SWGet_Name ("LocationCode","Tbl_Location", "LocationName",str);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        }
                        else
                        {
                            string str = (string)ChkProductList.Items[i];
                        }
                    }


                    DtData2 = new DataTable();
                    DRow2 = null;
                    DtAllocate1 = new DataTable();
                    DtData2.Columns.Add(new DataColumn("Customer", typeof(String)));

                    for (int i = 0; i < ChkCustomer.Items.Count; i++)
                    {
                        if (ChkCustomer.GetItemChecked(i))
                        {
                            string str = (string)ChkCustomer.Items[i];
                            DRow2 = DtData2.NewRow();
                            DRow2["Customer"] = str;
                            DtData2.Rows.Add(DRow2);
                            DtAllocate1 = DtData2;
                        }
                        else
                        {
                            string str = (string)ChkCustomer.Items[i];
                        }
                    }


                    //if (CmbType.Text == "")
                    //{
                    //    MessageBox.Show("Type Should Be Must", SW.strCompanyName);
                    //    return;
                    //}

                    //if (CmpReportType.Text == "")
                    //{
                    //    MessageBox.Show("Report Type Should Be Must", SW.strCompanyName);
                    //    return;
                    //}

                    progressBar1.Value = 1;
                    progressBar1.Maximum = 100;
                    progressBar1.Visible = true;
                    progressBar1.PerformStep();

                    progressBar1.Value = 15;
                    progressBar1.CreateGraphics().DrawString(15 + "%", new Font("Bodoni MT", (float)10, FontStyle.Regular), Brushes.Black, new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
                    CmbType.Text = "RM";
                    DtData1.Rows.Clear();
                    progressBar1.Value = 45;
                  //  GrdPOFlx.DataSource = DtData1;
              
                    //DtFG = BL.SelectRawMatDetails("", TxtYear.Text, TxtYear.Text, TxtLocationCode.Text, "Mrp", CmbMonth.Text, "Customer Schedule", DtFG);
                   //// DtFG = BL.SelectRawMatDetails("", CmbMonth.Text, TxtYear.Text, TxtLocationCode.Text, "Mrp", "",CmpReportType.Text, DtFG, CmbType.Text);
                    //Convert.ToString(CmbMonth.SelectedIndex)

                    AllDATA = BL.SelectRawMatDetailsnew(TxtSubGroupCode.Text, CmbMonth.Text, TxtYear.Text, TxtLocationCode.Text, "MRP",Convert.ToString(CmbMonth.SelectedIndex + 1), "Customer Schedule Based", DtAllocate, "RMnew",DtAllocate1);
                  //  GrdPOFlx.DataSource = DtFG;
                    if (AllDATA.Tables[0].Rows.Count > 0)
                    {
                      
                        GrdPOFlx.DataSource = AllDATA.Tables[0];
                        //GrdPOFlx.AllowMerging = AllowMergingEnum.Free;
                        //GrdPOFlx.set_MergeCol(1, true);
                        //GrdPOFlx.set_MergeCol(2, true);
                        //GrdPOFlx.set_MergeCol(3, true);
                        //GrdPOFlx.set_MergeCol(4, true);

                        SW.SWRowHeaderNocomp(GrdPOFlx);
                        GrdPOFlx.AutoSizeCols();
                        GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, true);


                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GrdPOFlx.Rows - 1, 5, Color.SkyBlue);
                        //*sharmi///////
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 6, GrdPOFlx.Rows - 1, 18, Color.LightYellow);
                        //if (CmbType.Text == "RM")
                        //{
                        //    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 21, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.LightSalmon);
                        //}
                        //*
                        progressBar1.Value = 15;
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.Tomato);
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.Black);
                    }
                    if (AllDATA.Tables[1].Rows.Count > 0)
                    {

                        ClassicSubAss.DataSource = AllDATA.Tables[1];
                        //ClassicSubAss.AllowMerging = AllowMergingEnum.Free;
                        //ClassicSubAss.set_MergeCol(1, true);
                        //ClassicSubAss.set_MergeCol(2, true);
                        //ClassicSubAss.set_MergeCol(3, true);
                        //ClassicSubAss.set_MergeCol(4, true);

                        SW.SWRowHeaderNocomp(GrdPOFlx);
                        ClassicSubAss.AutoSizeCols();
                        ClassicSubAss.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, ClassicSubAss.Rows - 1, 0, ClassicSubAss.Rows - 1, ClassicSubAss.Cols - 1, true);


                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GrdPOFlx.Rows - 1, 5, Color.SkyBlue);
                        //*sharmi///////
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 6, GrdPOFlx.Rows - 1, 18, Color.LightYellow);
                        //if (CmbType.Text == "RM")
                        //{
                        //    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 21, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.LightSalmon);
                        //}
                        //*
                        progressBar1.Value = 15;
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.Tomato);
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.Black);
                    }
                   
                    if (AllDATA.Tables[2].Rows.Count > 0)
                    {

                        GrdBlank.DataSource = AllDATA.Tables[2];
                        //GrdBlank.AllowMerging = AllowMergingEnum.Free;
                        //GrdBlank.set_MergeCol(1, true);
                        //GrdBlank.set_MergeCol(2, true);
                        ////GrdBlank.set_MergeCol(3, true);
                        //GrdBlank.set_MergeCol(4, true);

                        SW.SWRowHeaderNocomp(GrdBlank);
                        GrdBlank.AutoSizeCols();
                        GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdBlank.Rows - 1, 0, GrdBlank.Rows - 1, GrdBlank.Cols - 1, true);


                        //GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GrdBlank.Rows - 1, 14, Color.SkyBlue);
                        //GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 15, GrdBlank.Rows - 1, 29, Color.LightYellow);
                        //GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 30, GrdBlank.Rows - 1, GrdBlank.Cols - 1, Color.LightSalmon);
                        //GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdBlank.Rows - 1, 0, GrdBlank.Rows - 1, GrdBlank.Cols - 1, true);
                        //GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdBlank.Rows - 1, 0, GrdBlank.Rows - 1, GrdBlank.Cols - 1, Color.Tomato);
                        //GrdBlank.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdBlank.Rows - 1, 0, GrdBlank.Rows - 1, GrdBlank.Cols - 1, Color.Black);
                        progressBar1.Value = 30;
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.Tomato);
                        //GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdPOFlx.Rows - 1, 0, GrdPOFlx.Rows - 1, GrdPOFlx.Cols - 1, Color.Black);
                    }

                    if (AllDATA.Tables[3].Rows.Count > 0)
                    {
                        GrdStandard.DataSource = AllDATA.Tables[3];
                        SW.SWRowHeaderNocomp(GrdStandard);
                        GrdStandard.AutoSizeCols();

                        //GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GrdStandard.Rows - 1, 2, Color.SkyBlue);
                        //GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 3, GrdStandard.Rows - 1, 16, Color.LightYellow);
                        //GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 17, GrdStandard.Rows - 1, GrdStandard.Cols - 1, Color.LightSalmon);
                        //GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdStandard.Rows - 1, 0, GrdStandard.Rows - 1, GrdStandard.Cols - 1, true);
                        //GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdStandard.Rows - 1, 0, GrdStandard.Rows - 1, GrdStandard.Cols - 1, Color.Tomato);
                        //GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdStandard.Rows - 1, 0, GrdStandard.Rows - 1, GrdStandard.Cols - 1, Color.Black);
                        progressBar1.Value = 45;
                    }
                    if (AllDATA.Tables[4].Rows.Count > 0)
                    {
                        GrdStdGrade.DataSource = AllDATA.Tables[4];
                        SW.SWRowHeaderNocomp(GrdStdGrade);
                        GrdStdGrade.AutoSizeCols();
                        //GrdStdGrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GrdStdGrade.Rows - 1, 6, Color.SkyBlue);
                        //GrdStdGrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 7, GRDITEMplan.Rows - 1, GrdStdGrade.Cols - 1, Color.LightYellow);
                        ////GrdStdGrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 17, GRDITEMplan.Rows - 1, 20, Color.LightSalmon);
                        //GrdStdGrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdStdGrade.Rows - 1, 0, GrdStdGrade.Rows - 1, GrdStdGrade.Cols - 1, true);
                        //GrdStdGrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdStdGrade.Rows - 1, 0, GrdStdGrade.Rows - 1, GrdStdGrade.Cols - 1, Color.Tomato);
                        //GrdStdGrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdStdGrade.Rows - 1, 0, GrdStdGrade.Rows - 1, GrdStdGrade.Cols - 1, Color.Black);
                        progressBar1.Value = 60;
                    }
                    if (AllDATA.Tables[5].Rows.Count > 0)
                    {
                        GRDITEMplan.DataSource = AllDATA.Tables[5];
                        SW.SWRowHeaderNocomp(GRDITEMplan);
                        GRDITEMplan.AutoSizeCols();
                        //GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GRDITEMplan.Rows - 1, 6, Color.SkyBlue);
                        //GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 7, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, Color.LightYellow);
                        ////GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 17, GRDITEMplan.Rows - 1, 20, Color.LightSalmon);
                        //GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GRDITEMplan.Rows - 1, 0, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, true);
                        //GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GRDITEMplan.Rows - 1, 0, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, Color.Tomato);
                        //GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GRDITEMplan.Rows - 1, 0, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, Color.Black);
                        progressBar1.Value = 75;
                    }
                    if (AllDATA.Tables[6].Rows.Count > 0)
                    {
                        GRDstandarditemothers.DataSource = AllDATA.Tables[6];
                        SW.SWRowHeaderNocomp(GRDstandarditemothers);
                        GRDstandarditemothers.AutoSizeCols();
                        //GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, GRDstandarditemothers.Rows - 1, 2, Color.SkyBlue);
                        //GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 3, GRDstandarditemothers.Rows - 1, 10, Color.LightYellow);
                        //GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 11, GRDstandarditemothers.Rows - 1, 14, Color.LightSalmon);
                        //GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GRDstandarditemothers.Rows - 1, 0, GRDstandarditemothers.Rows - 1, GRDstandarditemothers.Cols - 1, true);
                        //GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GRDstandarditemothers.Rows - 1, 0, GRDstandarditemothers.Rows - 1, GRDstandarditemothers.Cols - 1, Color.Tomato);
                        //GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GRDstandarditemothers.Rows - 1, 0, GRDstandarditemothers.Rows - 1, GRDstandarditemothers.Cols - 1, Color.Black);
                        progressBar1.Value = 90;
                    }
                  
                    //if (AllDATA.Tables[6].Rows.Count > 0)
                    //{

                    //    BVWise.DataSource = AllDATA.Tables[6];
                    //    SW.SWRowHeaderNocomp(BVWise);
                    //    BVWise.AutoSizeCols();
                    //    BVWise.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 1, BVWise.Rows - 1, 2, Color.SkyBlue);
                    //    BVWise.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 3, BVWise.Rows - 1, 9, Color.LightYellow);
                    //    BVWise.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 10, BVWise.Rows - 1, BVWise.Cols - 1, Color.LightSalmon);
                    //    BVWise.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, BVWise.Rows - 1, 0, BVWise.Rows - 1, BVWise.Cols - 1, true);
                    //    BVWise.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, BVWise.Rows - 1, 0, BVWise.Rows - 1, BVWise.Cols - 1, Color.Tomato);
                    //    BVWise.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, BVWise.Rows - 1, 0, BVWise.Rows - 1, BVWise.Cols - 1, Color.Black);
                    //    progressBar1.Value = 99;
                    //}
                    DtData2.Rows.Clear();
                    progressBar1.Value = 45;                 
                    SW.SWRowHeaderNocomp(GrdStandard);
                    GrdStandard.AutoSizeCols();                    
                    GrdStandard.AllowEditing = false;
                    //GrdPOFlx.AllowEditing = true;
                    //GrdPOFlx.set_MergeCol(1, true);
                    //GrdPOFlx.set_MergeCol(2, true);
                    //GrdPOFlx.set_MergeCol(3, true);
                    //GrdPOFlx.set_MergeCol(4, true);
                
                    progressBar1.Value = 100;
                    GrdPOFlx.AllowEditing = false;
                    MessageBox.Show("Process Completed", SW.strCompanyName);
                    progressBar1.Visible = false;

                }


                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }


        private void RawMaterialStdPlanningReport_Load(object sender, EventArgs e)
        {
            try
            {
             //  SelectLocation
                DataTable DSLoad = new DataTable();
                DSLoad = BL.SelectLocation("","RM");
            if (DSLoad.Rows.Count > 0)
            {
                for (int a = 0; a < DSLoad.Rows.Count; a++)
                {
                    ChkProductList.Items.Add(DSLoad.Rows[a]["LocationName"].ToString());
                }
            }
            DataTable DSLoad1 = new DataTable();
            DSLoad1 = BL.SelectLocation("", "RMCust");
            if (DSLoad1.Rows.Count > 0)
            {
                for (int a = 0; a < DSLoad1.Rows.Count; a++)
                {
                    ChkCustomer.Items.Add(DSLoad1.Rows[a]["CustomerCode"].ToString() + " | " + DSLoad1.Rows[a]["CustomerName"].ToString());
                }
            }
                GrdPOFlx.Rows = 1;
                TxtYear.Text = DateTime.Now.Year.ToString();
                RbDetailed.Checked = true;
                chkALLCate.Checked = true;
                ChkCust.Checked = true;
                CmpReportType.Text = "Customer Schedule Based";
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RawMaterialStdPlanningReport_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    SqlConnection con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Update Tbl_LoginDetails Set LoginStatus=0 Where UserName='" + MdlAuto.StrUserName + "'", con);
                    SqlDataReader TheReader = cmd.ExecuteReader();
                    TheReader.Close();
                    cmd.Dispose();
                    con.Close();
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

        private void TxtYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtYear.Text, e);
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPOFlx.SaveExcel(sfd.FileName, "RawMaterial Planning", FileFlags.IncludeFixedCells);
                ClassicSubAss.SaveExcel(sfd.FileName, "Sub Assembly", FileFlags.IncludeFixedCells);
                GrdBlank.SaveExcel(sfd.FileName, "Cumm. Blank", FileFlags.IncludeFixedCells);
                GrdStandard.SaveExcel(sfd.FileName, "Cumm. Standard Sheet", FileFlags.IncludeFixedCells);
                GrdStdGrade.SaveExcel(sfd.FileName, "Cumm. Standard & Grade", FileFlags.IncludeFixedCells);
                //BVWise.SaveExcel(sfd.FileName, "BV Wise", FileFlags.IncludeFixedCells);
                GRDITEMplan.SaveExcel(sfd.FileName, "Other Item Planning", FileFlags.IncludeFixedCells);
                GRDstandarditemothers.SaveExcel(sfd.FileName, "Other Standard Item", FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            //GrdPOFlx.Rows = 1;
            GrdPOFlx.DataSource = null;
            SW.SWCntrlsClear(this);
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        if ((Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "SWOT" || (Convert.ToString(MdlAuto.StrUserName).ToUpper()) == "ADMIN")
                        {
                            SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                            SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        break;
                    case "SubGroupCode":

                        SW.SWComSearch("Select distinct c.SubGroup,d.SubGroupName from Tbl_SchMonthHd a,Tbl_SchMonthdt b,Tbl_ItemHd c,Tbl_ItemSubGroup d where a.MonthSchNo = b.MonthSchNo  and c.SubGroup=d.SubGroupCode and c.MainGroup=d.MainGroupCode and  b.PartCode=c.ItemCode and a.ScheduleMonth='" + CmbMonth.Text + "' and a.ScheduleYear='" + TxtYear.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "' ", "SubGroupCode", "a.SubGroup", "b.SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");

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
                        //PnlSchedule.Visible = false;
                        //TxtJCNo.Focus();
                        break;
                    case "SubGroupCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        //PnlSchedule.Visible = false;
                        //TxtJCNo.Focus();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (BtnProcess.Text == "&Process")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RawMatStdPlanning");
                    FrmV.Show(this);

                }
                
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
                LblHp.Visible = true;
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
                if ((BtnProcess.Text == "&Process") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RawMatStdPlanning");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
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
                if ((BtnProcess.Text == "&Process") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RawMatStdPlanning");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmpReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

            //if (tabControl1.SelectedTab.Text == "Raw Material Planning")
            //{
            //    GrdPOFlx.DataSource = AllDATA.Tables[0];
            //}
            //else if (tabControl1.SelectedTab.Text == "Standard Item")
            //{
            //    GrdStandard.DataSource = AllDATA.Tables[1];
            //    SW.SWRowHeaderNocomp(GrdStandard);
            //    GrdStandard.AutoSizeCols();
            //    GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 1, 11, GrdStandard.Rows - 1, 13, Color.LightYellow);
            //    GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GrdStandard.Rows - 1, 0, GrdStandard.Rows - 1, GrdStandard.Cols - 1, true);
            //    GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GrdStandard.Rows - 1, 0, GrdStandard.Rows - 1, GrdStandard.Cols - 1, Color.Tomato);
            //    GrdStandard.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GrdStandard.Rows - 1, 0, GrdStandard.Rows - 1, GrdStandard.Cols - 1, Color.Black);
               
            //}
            //else if (tabControl1.SelectedTab.Text == "Others Item Planning")
            //{
            //    GRDITEMplan.DataSource = AllDATA.Tables[2];
            //    SW.SWRowHeaderNocomp(GRDITEMplan);
            //    GRDITEMplan.AutoSizeCols();
            //    GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GRDITEMplan.Rows - 1, 0, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, true);
            //    GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GRDITEMplan.Rows - 1, 0, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, Color.Tomato);
            //    GRDITEMplan.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GRDITEMplan.Rows - 1, 0, GRDITEMplan.Rows - 1, GRDITEMplan.Cols - 1, Color.Black);
 
            //}
            //else if (tabControl1.SelectedTab.Text == "Others Standard Item")
            //{
            //    GRDstandarditemothers.DataSource = AllDATA.Tables[3];
            //    SW.SWRowHeaderNocomp(GRDITEMplan);
            //    GRDstandarditemothers.AutoSizeCols();
            //    GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GRDstandarditemothers.Rows - 1, 0, GRDstandarditemothers.Rows - 1, GRDstandarditemothers.Cols - 1, true);
            //    GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GRDstandarditemothers.Rows - 1, 0, GRDstandarditemothers.Rows - 1, GRDstandarditemothers.Cols - 1, Color.Tomato);
            //    GRDstandarditemothers.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpForeColor, GRDstandarditemothers.Rows - 1, 0, GRDstandarditemothers.Rows - 1, GRDstandarditemothers.Cols - 1, Color.Black);
 
            //}
        }

        private void TxtSubGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if (BtnProcess.Text == "&Process")
                    {
                        Callsearch("SubGroupCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RawMatStdPlanning");
                        FrmV.Show(this);

                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {

                    if ((BtnProcess.Text == "&Process") && e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SubGroupCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RawMatStdPlanning");
                            FrmV.Show(this);

                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty",SW.strCompanyName);
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    if ((BtnProcess.Text == "&Process") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubGroupCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RawMatStdPlanning");
                        FrmV.Show(this);
                        e.Handled = true;

                    }
                }
                else
                {
                    MessageBox.Show("Location Code Should Not be Empty",SW.strCompanyName);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            PnlPopup.SendToBack();
        }

        private void GrdPOFlx_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdPOFlx.RowSel > 0)
            {
                DataTable DS = new DataTable();
                DataTable DtProcess = new DataTable();
                DataTable DtFG = new DataTable();
                DataTable DtData1 = new DataTable();


                    DtData = new DataTable();
                    DRow = null;
                    DtAllocate = new DataTable();
                    DtData.Columns.Add(new DataColumn("CostCategory", typeof(String)));

                    for (int i = 0; i < ChkProductList.Items.Count; i++)
                    {
                        if (ChkProductList.GetItemChecked(i))
                        {
                            string str = (string)ChkProductList.Items[i];
                            DRow = DtData.NewRow();
                            DRow["CostCategory"] = SW.SWGet_Name ("LocationCode","Tbl_Location", "LocationName",str);
                            DtData.Rows.Add(DRow);
                            DtAllocate = DtData;
                        }
                        else
                        {
                            string str = (string)ChkProductList.Items[i];
                        }
                    }



                int Row = GrdPOFlx.RowSel;
                int Col = GrdPOFlx.ColSel;
                if (GrdPOFlx.ColSel == 19)
                {
                    
                    
                    
                    if (Convert.ToString(GrdPOFlx[Row, 19]) != "0.00")
                    {
                        //if ((int)e.KeyCode == (int)Keys.Enter)
                        //{
                          //  AllDATA = BL.SelectRawMatDetailsnew(Convert.ToString(GrdPOFlx[Row, 3]), Convert.ToString(GrdPOFlx[Row, 7]), TxtYear.Text, TxtLocationCode.Text, "MRP1", "", "Customer Schedule Based", DtData1, "RMnew", DtFG);

                            //int keyCode = (int)Keys.F1;
                            //int Selectedrow = GrdPLA.Row;
                            //int selectedcol = GrdPLA.Col;
                          
                                //if (Selectedrow > 0)
                                //{
                                if (e.KeyCode == Keys.Enter)
                                {
                                    DataTable Data1 = new DataTable();
                                    Data1 = BL.SelectRawMatDetailsPopup(Convert.ToString(GrdPOFlx[Row, 3]), Convert.ToString(GrdPOFlx[Row, 6]), Convert.ToString(GrdPOFlx[Row, 16]), DtAllocate);

                                    if (Data1.Rows.Count > 0)
                                    {
                                        PnlPopup.Visible = true;
                                        GrdPopup.Visible = true;
                                        //GrdPopup.Rows.Fixed = 2;
                                        //GrdPopup.Cols.Fixed = 1;
                                        GrdPopup.Rows = 1;
                                        GrdPopup.Cols = 6;
                                        GrdPopup[0, 1] = "Item code";
                                        GrdPopup[0, 2] = "Stock Qty";
                                        GrdPopup[0, 3] = "Norms";
                                        GrdPopup[0, 4] = "Total Stock Qty";
                                        GrdPopup[0, 5] = "Flag";

                                        for (int i = 0; i < Data1.Rows.Count; i++)
                                        {
                                            GrdPopup.Rows = GrdPopup.Rows + 1;
                                            GrdPopup[GrdPopup.Rows - 1, 1] = Data1.Rows[i]["Itemcode"].ToString();
                                            GrdPopup[GrdPopup.Rows - 1, 2] = Data1.Rows[i]["StkQty"].ToString();
                                            GrdPopup[GrdPopup.Rows - 1, 3] = Data1.Rows[i]["Norms"].ToString();
                                            GrdPopup[GrdPopup.Rows - 1, 4] = Data1.Rows[i]["TotalStkQty"].ToString();
                                            GrdPopup[GrdPopup.Rows - 1, 5] = Data1.Rows[i]["StkType"].ToString();

                                        }
                                        GrdPopup.AutoSizeCols();
                                        SW.SWRowHeaderNocomp(GrdPopup);

                                        GrdPopup.AllowMerging = AllowMergingEnum.Free;
                                        PnlPopup.BringToFront();
                                    }
                                }
                                else
                                {
                                    GrdPopup.Rows = 1;
                                    PnlPopup.Visible = false;

                                }
                            
                            
                            //if (AllDATA.Tables[0].Rows.Count > 0)
                            //{
                            //    GrdPopup.Rows = 1;
                            //    GrdPopup.Cols = 7;
                            //    //GrdPOFlx.FrozenCols = 2;
                            //    GrdPopup[0, 0] = "Sl No";
                            //    GrdPopup[0, 1] = "Final Stock";
                            //    GrdPopup[0, 2] = "WIP Stock";
                            //    GrdPopup[0, 3] = "SC Stock";
                            //    GrdPopup[0, 4] = "Issue Stock";
                            //    GrdPopup[0, 5] = "Item Stock";
                            //    GrdPopup[0, 6] = "Total Stock";

                            //    for (int i = 0; i < AllDATA.Tables[0].Rows.Count; i++)
                            //    {
                            //        GrdPopup.Rows = GrdPopup.Rows + 1;
                            //        GrdPopup[GrdPopup.Rows - 1, 1] = AllDATA.Tables[0].Rows[i]["FGstk"].ToString();
                            //        GrdPopup[GrdPopup.Rows - 1, 2] = AllDATA.Tables[0].Rows[i]["WipStk"].ToString();
                            //        GrdPopup[GrdPopup.Rows - 1, 3] = AllDATA.Tables[0].Rows[i]["ScStk"].ToString();
                            //        GrdPopup[GrdPopup.Rows - 1, 4] = AllDATA.Tables[0].Rows[i]["IssueStk"].ToString();
                            //        GrdPopup[GrdPopup.Rows - 1, 5] = AllDATA.Tables[0].Rows[i]["ItemStk"].ToString();
                            //        GrdPopup[GrdPopup.Rows - 1,6] = AllDATA.Tables[0].Rows[i]["TotalStock"].ToString();

                            //    }
                            //    SW.SWRowHeaderNocomp(GrdPopup);
                            //    PnlPopup.BringToFront();
                            //}
                      //  }

                    }
                }
            }
        }

        private void GRDITEMplan_KeyDown(object sender, KeyEventArgs e)
        {
            if (GRDITEMplan.RowSel > 0)
            {
                DataTable DS = new DataTable();
                DataTable DtProcess = new DataTable();
                DataTable DtFG = new DataTable();
                DataTable DtData1 = new DataTable();

                int Row = GRDITEMplan.RowSel;
                int Col = GRDITEMplan.ColSel;
                if (GRDITEMplan.ColSel == 19)
                {
                    if (Convert.ToString(GRDITEMplan[Row, 19]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            AllDATA = BL.SelectRawMatDetailsnew(Convert.ToString(GRDITEMplan[Row, 3]), Convert.ToString(GRDITEMplan[Row, 7]), TxtYear.Text, TxtLocationCode.Text, "MRP1", "", "Customer Schedule Based", DtData1, "RMnew", DtFG);
                            if (AllDATA.Tables[0].Rows.Count > 0)
                            {
                                GrdPopup.Rows = 1;
                                GrdPopup.Cols = 7;
                                //GrdPOFlx.FrozenCols = 2;
                                GrdPopup[0, 0] = "Sl No";
                                GrdPopup[0, 1] = "Final Stock";
                                GrdPopup[0, 2] = "WIP Stock";
                                GrdPopup[0, 3] = "SC Stock";
                                GrdPopup[0, 4] = "Issue Stock";
                                GrdPopup[0, 5] = "Item Stock";
                                GrdPopup[0, 6] = "Total Stock";

                                for (int i = 0; i < AllDATA.Tables[0].Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1;
                                    GrdPopup[GrdPopup.Rows - 1, 1] = AllDATA.Tables[0].Rows[i]["FGstk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = AllDATA.Tables[0].Rows[i]["WipStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 3] = AllDATA.Tables[0].Rows[i]["ScStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 4] = AllDATA.Tables[0].Rows[i]["IssueStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 5] = AllDATA.Tables[0].Rows[i]["ItemStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 6] = AllDATA.Tables[0].Rows[i]["TotalStock"].ToString();

                                }
                                SW.SWRowHeaderNocomp(GrdPopup);
                                PnlPopup.BringToFront();
                            }
                        }

                    }
                }
            }
        }

        private void GRDstandarditemothers_KeyDown(object sender, KeyEventArgs e)
        {
            if (GRDstandarditemothers.RowSel > 0)
            {
                DataTable DS = new DataTable();
                DataTable DtProcess = new DataTable();
                DataTable DtFG = new DataTable();
                DataTable DtData1 = new DataTable();

                int Row = GRDstandarditemothers.RowSel;
                int Col = GRDstandarditemothers.ColSel;
                if (GRDstandarditemothers.ColSel == 15)
                {
                    if (Convert.ToString(GRDstandarditemothers[Row, 15]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            AllDATA = BL.SelectRawMatDetailsnew(Convert.ToString(GRDstandarditemothers[Row, 1]), Convert.ToString(GRDstandarditemothers[Row, 7]), TxtYear.Text, TxtLocationCode.Text, "MRP2", "", "Customer Schedule Based", DtData1, "RMnew", DtFG);
                            if (AllDATA.Tables[0].Rows.Count > 0)
                            {
                                GrdPopup.Rows = 1;
                                GrdPopup.Cols = 7;
                                //GrdPOFlx.FrozenCols = 2;
                                GrdPopup[0, 0] = "Sl No";
                                GrdPopup[0, 1] = "Final Stock";
                                GrdPopup[0, 2] = "WIP Stock";
                                GrdPopup[0, 3] = "SC Stock";
                                GrdPopup[0, 4] = "Issue Stock";
                                GrdPopup[0, 5] = "Item Stock";
                                GrdPopup[0, 6] = "Total Stock";

                                for (int i = 0; i < AllDATA.Tables[0].Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1;
                                    GrdPopup[GrdPopup.Rows - 1, 1] = AllDATA.Tables[0].Rows[i]["FGstk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = AllDATA.Tables[0].Rows[i]["WipStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 3] = AllDATA.Tables[0].Rows[i]["ScStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 4] = AllDATA.Tables[0].Rows[i]["IssueStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 5] = AllDATA.Tables[0].Rows[i]["ItemStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 6] = AllDATA.Tables[0].Rows[i]["TotalStock"].ToString();

                                }
                                SW.SWRowHeaderNocomp(GrdPopup);
                                PnlPopup.BringToFront();
                            }
                        }

                    }
                }
            }
        }

        private void GrdStandard_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdStandard.RowSel > 0)
            {
                DataTable DS = new DataTable();
                DataTable DtProcess = new DataTable();
                DataTable DtFG = new DataTable();
                DataTable DtData1 = new DataTable();

                int Row = GrdStandard.RowSel;
                int Col = GrdStandard.ColSel;
                if (GrdStandard.ColSel == 14)
                {
                    if (Convert.ToString(GrdStandard[Row, 14]) != "0.00")
                    {
                        if ((int)e.KeyCode == (int)Keys.Enter)
                        {
                            AllDATA = BL.SelectRawMatDetailsnew(Convert.ToString(GrdStandard[Row, 1]), Convert.ToString(GRDstandarditemothers[Row, 7]), TxtYear.Text, TxtLocationCode.Text, "MRP3", "", "Customer Schedule Based", DtData1, "RMnew", DtFG);
                            if (AllDATA.Tables[0].Rows.Count > 0)
                            {
                                GrdPopup.Rows = 1;
                                GrdPopup.Cols = 7;
                                //GrdPOFlx.FrozenCols = 2;
                                GrdPopup[0, 0] = "Sl No";
                                GrdPopup[0, 1] = "Final Stock";
                                GrdPopup[0, 2] = "WIP Stock";
                                GrdPopup[0, 3] = "SC Stock";
                                GrdPopup[0, 4] = "Issue Stock";
                                GrdPopup[0, 5] = "Item Stock";
                                GrdPopup[0, 6] = "Total Stock";

                                for (int i = 0; i < AllDATA.Tables[0].Rows.Count; i++)
                                {
                                    GrdPopup.Rows = GrdPopup.Rows + 1;
                                    GrdPopup[GrdPopup.Rows - 1, 1] = AllDATA.Tables[0].Rows[i]["FGstk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 2] = AllDATA.Tables[0].Rows[i]["WipStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 3] = AllDATA.Tables[0].Rows[i]["ScStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 4] = AllDATA.Tables[0].Rows[i]["IssueStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 5] = AllDATA.Tables[0].Rows[i]["ItemStk"].ToString();
                                    GrdPopup[GrdPopup.Rows - 1, 6] = AllDATA.Tables[0].Rows[i]["TotalStock"].ToString();

                                }
                                SW.SWRowHeaderNocomp(GrdPopup);
                                PnlPopup.BringToFront();
                            }
                        }

                    }
                }
            }
        }

        private void chkALLCate_CheckedChanged(object sender, EventArgs e)
        {
            if (chkALLCate.Checked == true)
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, true);
            }
            else
            {
                for (int i = 0; i < ChkProductList.Items.Count; i++) ChkProductList.SetItemChecked(i, false);
            }
        }

        private void ChkCust_CheckedChanged(object sender, EventArgs e)
        {

            if (ChkCust.Checked == true)
            {
                for (int i = 0; i < ChkCustomer.Items.Count; i++) ChkCustomer.SetItemChecked(i, true);
            }
            else
            {
                for (int i = 0; i < ChkCustomer.Items.Count; i++) ChkCustomer.SetItemChecked(i, false);
            }
        }

        private void GrdPOFlx_Click(object sender, EventArgs e)
        {

        }
    }
}
