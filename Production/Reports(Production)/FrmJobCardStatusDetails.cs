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
    public partial class FrmJobCardStatusDetails : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        System.Data.DataTable DtProcess = new System.Data.DataTable();
        DataTable DtAllocatetmp = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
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

        public FrmJobCardStatusDetails()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(GridItemTransOld);
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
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
                    case "ItemCode":
                        if (txtPartCode.Text == "")
                        {
                            SW.SWComSearch("Select Distinct a.JobcardNo,a.JobcardDate,a.ItemCode,a.ItemName,b.CustomerPartNo from  ViwJobCard a,Tbl_ItemHd b where  a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' ", "ItemCode", "a.Jobcardno", "a.JobcardDate", this, "where", "Jobcard No", "Jobcard Date", "Desc", "a.ItemCode", "Part No", "a.ItemName", "Part Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select Distinct a.JobcardNo,a.JobcardDate,a.ItemCode,a.ItemName,b.CustomerPartNo from  ViwJobCard a,Tbl_ItemHd b where  a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.ItemCode='"+ txtPartCode.Text +"' ", "ItemCode", "a.Jobcardno", "a.JobcardDate", this, "where", "Jobcard No", "Jobcard Date", "Desc", "a.ItemCode", "Part No", "a.ItemName", "Part Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "PartCode":
                        if (TxtItemCode.Text == "")
                        {
                            SW.SWComSearch("Select Distinct a.ItemCode,a.ItemName,b.CustomerPartNo from  ViwJobCard a,Tbl_ItemHd b where  a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' ", "PartCode", "a.ItemCode", "a.ItemName", this, "where", "Part Code", "Part Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select Distinct a.ItemCode,a.ItemName,b.CustomerPartNo from  ViwJobCard a,Tbl_ItemHd b where  a.ItemCode=b.ItemCode and a.LocationCode='" + TxtLocCode.Text + "' and a.Jobcardno='" + TxtItemCode.Text + "' ", "PartCode", "a.ItemCode", "a.ItemName", this, "where", "Part Code", "Part Name", "Desc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                
                    case "ItemCode":
                        TxtItemName.Text = FrmView.listvar;
                        TxtItemCode.Text = FrmView.listvar;
                        GridItemTrans.Rows = 1;
                        GridItemTrans.FixedRows = 1;
                        GridItemTrans.Cols = 1;
                        break;

                    case "PartCode":
                        txtPartCode.Text = FrmView.listvar;
                        txtPartName.Text = FrmView.ListSubVar;
                        GridItemTrans.Rows = 1;
                        GridItemTrans.FixedRows = 1;
                        GridItemTrans.Cols = 1;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        GridItemTrans.Rows = 1;
                        GridItemTrans.FixedRows = 1;
                        GridItemTrans.Cols = 1;
                        break;

                    case "MainGroup":
                        TxtMain.Text = FrmView.listvar;
                        
                        break;

                    case "SubGroup":
                        TxtSub.Text = FrmView.ListSubVar1;
                        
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

        private void FrmJobInitiationNote_FormClosing(object sender, FormClosingEventArgs e)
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


        private void FrmJobInitiationNote_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                // Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Jobcard Details", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockDetails");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StockDetails");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            
        }

        private void TxtGroupcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            DataTable DtProduction = new DataTable();
            DataTable DtPending = new DataTable();
            DataTable DtRejected = new DataTable();

            Double Totaljobcardqty=0, stockQty=0, RejectionQty=0, StWeight=0, SCrap=0, TotalWeight=0, PendingQty=0,TotRejQty=0.00,
                jobcardqty1=0, stockQty1=0, RejectionQty1=0, StWeight1=0, SCrap1=0, TotalWeight1=0, PendingQty1 = 0, singlecomponentweight = 0;
            if (TxtLocCode.Text == "")
            {
                MessageBox.Show("Select The Location Code", SW.strCompanyName);
                TxtLocCode.Focus();
                return;
            }

            if (TxtItemCode.Text == "" && txtPartCode.Text=="")
            {
                MessageBox.Show("Select Jobcard No or Part Name", SW.strCompanyName);
                TxtItemCode.Focus();
                return;
            
            }

            if (TxtLocCode.Text != "" )
            {
                Double JobcardQty;
                progressBar1.Value = 1;
                progressBar1.Maximum = 100;
                progressBar1.Visible = true;
                progressBar1.PerformStep();
              //  Double jobcardqty, stockQty, RejectionQty, StWeight, SCrap, TotalWeight, PendingQty,
              //jobcardqty1, stockQty1, RejectionQty1, StWeight1, SCrap1, TotalWeight1, PendingQty1 = 0;

                progressBar1.Value = 15;
                progressBar1.CreateGraphics().DrawString(15 + "%", new Font("Bodoni MT", (float)10, FontStyle.Regular), Brushes.Black, new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));


                DtProcess = BL.SelectJobcardstatus(TxtItemCode.Text,txtPartCode.Text, "", TxtLocCode.Text, "JobCard");
                DtProduction = BL.SelectJobcardstatus(TxtItemCode.Text,txtPartCode.Text, "", TxtLocCode.Text, "Production Stock");
                DtPending = BL.SelectJobcardstatus(TxtItemCode.Text,txtPartCode.Text, "", TxtLocCode.Text, "Pending Stock");
                DtRejected = BL.SelectJobcardstatus(TxtItemCode.Text, txtPartCode.Text, "", TxtLocCode.Text, "Rejctecd Stock");
               
                if (DtProcess.Rows.Count > 0)
                {

                    GridItemTrans.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GridItemTrans.Rows = 2;
                    GridItemTrans.FixedRows = 2;
                    GridItemTrans.Cols =22;

                    ///  GridItemTrans.WordWrap = true;
                    /// GridItemTrans.set_ColWidth(2,125);

                    GridItemTrans.set_MergeRow(0, true);

                    for (int i = 1; i <= 10; i++)
                    {
                        GridItemTrans[0, i] = "Jobcard Details";
                        GridItemTrans.set_MergeCol(i, true);
                    }

                    for (int i = 11; i <= 14; i++)
                    {
                        GridItemTrans[0, i] = "Stock Details ";
                        GridItemTrans.set_MergeCol(i, true);
                    }

                    //for (int i = 15; i <= 20; i++)
                    //{
                    //    GridItemTrans[0, i] = "Pending Details";
                    //    GridItemTrans.set_MergeCol(i, true);
                    //}

                     
                    GridItemTrans[1, 1] = "Sl No";
                    GridItemTrans[1, 2] = "Jobcard No";
                    GridItemTrans[1, 3] = "Jobcard Date";
                    GridItemTrans[1, 4] = "Part No";
                    GridItemTrans[1, 5] = "Customer PartNo";
                    GridItemTrans[1, 6] = "Part Name";
                    GridItemTrans[1, 7] = "Jobcard Qty";
                    GridItemTrans[1, 8] = "Job Initiation";
                    GridItemTrans[1, 9] = "Material Request";
                    GridItemTrans[1, 10] = "Material Issue";
                    
                    GridItemTrans[1, 11] = "Stock Location";
                    GridItemTrans[1, 12] = "Item Code";
                    GridItemTrans[1, 13] = "Item Name";
                    GridItemTrans[1, 14] = "Produced Qty";
                    GridItemTrans[1, 15] = "Stock Qty";

                    GridItemTrans[1, 16] = "Rejection Qty";
                    GridItemTrans[1, 17] = "Weight (Kgs)";
                    GridItemTrans[1, 18] = "SCrap (Kgs)";
                    GridItemTrans[1, 19] = "Total Weight (Kgs)";
                    GridItemTrans[1, 20] = "Yet To Produce Qty";
                    GridItemTrans[1, 21] = "Pending Qty";
                    progressBar1.Maximum = DtProcess.Rows.Count;
                         
                    for (int i = 0; i < DtProcess.Rows.Count; i++)
                    {


                        GridItemTrans.Rows += 1;
                        GridItemTrans[GridItemTrans.Rows - 1, 1] = Convert.ToInt16(i + 1).ToString();
                        GridItemTrans[GridItemTrans.Rows - 1, 2] = DtProcess.Rows[i]["JobcardNo"];
                        GridItemTrans[GridItemTrans.Rows - 1, 3] = DtProcess.Rows[i]["JobCardDate"];
                        GridItemTrans[GridItemTrans.Rows - 1, 4] = DtProcess.Rows[i]["PartCode"];
                        GridItemTrans[GridItemTrans.Rows - 1, 5] = DtProcess.Rows[i]["CustomerPartNo"];
                        GridItemTrans[GridItemTrans.Rows - 1, 6] = DtProcess.Rows[i]["PartName"];
                        GridItemTrans[GridItemTrans.Rows - 1, 7] = DtProcess.Rows[i]["JobcardQty"];
                        Totaljobcardqty = Totaljobcardqty + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 7]);
                        GridItemTrans[GridItemTrans.Rows - 1, 8] = "";  // DtProcess.Rows[i]["JobIni"];
                        GridItemTrans[GridItemTrans.Rows - 1, 9] = "";  //  DtProcess.Rows[i]["MatRequest"];
                        GridItemTrans[GridItemTrans.Rows - 1, 10] =""; // DtProcess.Rows[i]["MatIssue"];
                        //GridItemTrans[GridItemTrans.Rows - 1, 20] = DtProcess.Rows[i]["JobCardType"];
 
                        string jobcardeype = SW.SWGet_Name("JobCardOpenType", "viwjobcard", "SubAssJobCardNo", Convert.ToString(DtProcess.Rows[i]["JobcardNo"]));
                        JobcardQty = Convert.ToDouble(DtProcess.Rows[i]["JobcardQty"]);
                        if (jobcardeype == "Regular Jobcard")
                        {
                          
                            if (Convert.ToInt16(DtProcess.Rows[i]["JobIni"]) > 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 8, GridItemTrans.Rows - 1, 8, Color.Green);
                            }
                            if (Convert.ToInt16(DtProcess.Rows[i]["JobIni"]) == 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 8, GridItemTrans.Rows - 1, 8, Color.Red);
                            }

                            if (Convert.ToInt16(DtProcess.Rows[i]["MatRequest"]) > 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 9, GridItemTrans.Rows - 1, 9, Color.Green);
                            }
                            if (Convert.ToInt16(DtProcess.Rows[i]["MatRequest"]) == 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 9, GridItemTrans.Rows - 1, 9, Color.Red);
                            }

                            if ((Convert.ToInt16(DtProcess.Rows[i]["MatIssue"])) == 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 10, GridItemTrans.Rows - 1, 10, Color.Red);
                            }
                            else if ((Convert.ToInt16(DtProcess.Rows[i]["MatCount"]) - Convert.ToInt16(DtProcess.Rows[i]["MatIssue"])) > 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 10, GridItemTrans.Rows - 1, 10, Color.Yellow);
                            }
                            else if ((Convert.ToInt16(DtProcess.Rows[i]["MatCount"]) - Convert.ToInt16(DtProcess.Rows[i]["MatIssue"])) == 0)
                            {
                                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 10, GridItemTrans.Rows - 1, 10, Color.Green);
                            }
                        }
                        else
                        {
                            GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 8, GridItemTrans.Rows - 1, 8, Color.Green);
                            GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 9, GridItemTrans.Rows - 1, 9, Color.Green);
                            GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, GridItemTrans.Rows - 1, 10, GridItemTrans.Rows - 1, 10, Color.Green);
                        }
                        if (DtProduction.Rows.Count > 0)
                        {
                            var Results = from row in DtProduction.AsEnumerable()
                                          where ((row.Field<string>("JobcardNo") == DtProcess.Rows[i]["JobcardNo"].ToString())// &&
                                          //(row.Field<string>("ItemCode").Substring(row.Field<string>("ItemCode").LastIndexOf('-') + 1) == DtProcess.Rows[i]["PartCode"].ToString())
                                          )
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                TotRejQty = 0;
                                for (int j = 0; j < Found.Rows.Count; j++)
                                {
                                    if (j > 0)
                                    {
                                        GridItemTrans.Rows += 1;
                                    }
                                    
                                        GridItemTrans[GridItemTrans.Rows - 1, 11] = Found.Rows[j]["StockLocation"];
                                        GridItemTrans[GridItemTrans.Rows - 1, 12] = Found.Rows[j]["ItemCode"];
                                        GridItemTrans[GridItemTrans.Rows - 1, 13] = Found.Rows[j]["ItemName"];

                                        GridItemTrans[GridItemTrans.Rows - 1, 15] = Convert.ToDouble(Found.Rows[j]["Quantity"]);
                                        stockQty = stockQty + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 15]);
                                 
                                        if (DtRejected.Rows.Count > 0)
                                        {
                                            var Results1 = from row in DtRejected.AsEnumerable()
                                                           where ((row.Field<string>("JobcardNo") == Found.Rows[j]["JobcardNo"].ToString()) &&
                                                           (row.Field<string>("StockLocation") == Found.Rows[j]["StockLocation"].ToString())
                                                           && (row.Field<string>("ItemCode") == Found.Rows[j]["ItemCode"].ToString()))
                                                           select row;
                                            DataTable Found1 = new DataTable();
                                            if (Results1.Any())
                                            {
                                                Found1 = Results1.CopyToDataTable();
                                            }
                                              Double Prodqty=0;
                                            if (Found1.Rows.Count > 0)
                                            {
                                                for (int k = 0; k < Found1.Rows.Count; k++)
                                                {
                                                    GridItemTrans[GridItemTrans.Rows - 1, 16] = Convert.ToDouble(Found1.Rows[k]["Rejected"]);
                                                    RejectionQty = RejectionQty + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 16]);
                                                    Prodqty = Convert.ToDouble(Found1.Rows[k]["ProdQty"]);
                                                   // RejectionQty = Convert.ToDouble(Found1.Rows[k]["Rejected"]);
                                                    //Totaljobcardqty = Convert.ToDouble(JobcardQty - (RejectionQty + PendingQty)).ToString("F3");
                                                    GridItemTrans[GridItemTrans.Rows - 1, 20] = Convert.ToDouble(JobcardQty - Prodqty - TotRejQty);
                                                    TotRejQty =TotRejQty+ Convert.ToDouble(Found1.Rows[k]["Rejected"]);
                                                    //RejectionQty = Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 20]) - RejectionQty;

                                                    GridItemTrans[GridItemTrans.Rows - 1, 14] = JobcardQty - (JobcardQty - Prodqty) ;
                                                   
                                                    PendingQty = PendingQty + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 19]);
                                                    DataSet DS = new DataSet();
                                                    DS = BL.Productionsettingscreenselectdt("SelectDt", "");
                                                    int row1 = DS.Tables[0].Rows.Count;
                                                    if (row1 > 0)
                                                    {
                                                        if (Convert.ToString(DS.Tables[0].Rows[0]["BOMType"]) == "Plastic")
                                                        {

                                                            Double SingleComWeight = Convert.ToDouble(SW.SWGet_Name("SingleComponentWeight", "Tbl_BOMHd", "PartCode", Convert.ToString(DtProcess.Rows[i]["PartCode"])));
                                                           
                                                            Double Qty = Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 15]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 16]);
                                                            GridItemTrans[GridItemTrans.Rows - 1, 17] =Convert.ToDouble( Math.Round(SingleComWeight * Qty,4)).ToString("F3");
                                                        }
                                                        else
                                                        {
                                                            Double Weight = Convert.ToDouble(SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(Found.Rows[j]["ItemCode"])));
                                                            Double Qty = Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 15]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 16]);
                                                            GridItemTrans[GridItemTrans.Rows - 1, 17] =Convert.ToDouble(Math.Round(Weight * Qty,4)).ToString("F3");
                                                        }
                                                    }

                                                    singlecomponentweight = Convert.ToDouble((SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(Found.Rows[j]["ItemCode"]))));
                                                    StWeight = StWeight+ Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 17]);
                                                    Double ScrapWeight = Convert.ToDouble((SW.SWGet_Name("Scrap", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(Found.Rows[j]["ItemCode"]))));
                                                    singlecomponentweight = Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 16]) * singlecomponentweight;
                                                    GridItemTrans[GridItemTrans.Rows - 1, 18] = Math.Round((Convert.ToDouble(Found1.Rows[k]["ProdQty"]) * ScrapWeight) + singlecomponentweight, 4).ToString("F3");
                                                    SCrap =SCrap + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 18]);
                                                    GridItemTrans[GridItemTrans.Rows - 1, 19] = Math.Round((Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 17]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 18])),4).ToString("F3");
                                                    TotalWeight = TotalWeight + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 19]);
                                                }
                                            }
                                            else
                                            {
                                                GridItemTrans[GridItemTrans.Rows - 1, 16] = "0";
                                                GridItemTrans[GridItemTrans.Rows - 1, 20] = "0";
                                                PendingQty = PendingQty+ Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 20]);
                                                DataSet DS = new DataSet();
                                                DS = BL.Productionsettingscreenselectdt("SelectDt", "");
                                                int row1 = DS.Tables[0].Rows.Count;
                                                if (row1 > 0)
                                                {
                                                    if (Convert.ToString(DS.Tables[0].Rows[0]["BOMType"]) == "Plastic")
                                                    {
                                                        Double SingleComWeight = Convert.ToDouble(SW.SWGet_Name("SingleComponentWeight", "Tbl_BOMHd", "PartCode", Convert.ToString(DtProcess.Rows[i]["PartCode"])));

                                                        Double Qty = Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 15]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 16]);
                                                        GridItemTrans[GridItemTrans.Rows - 1, 17] =Math.Round(SingleComWeight * Qty,4).ToString("F3");
                                                        Double ScrapWeight = Convert.ToDouble((SW.SWGet_Name("Scrap", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(Found.Rows[j]["ItemCode"]))));
                                                        GridItemTrans[GridItemTrans.Rows - 1, 18] = Math.Round((Prodqty * ScrapWeight),4).ToString("F3");
                                                        GridItemTrans[GridItemTrans.Rows - 1, 19] = Math.Round((Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 17]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 18])),4).ToString("F3");
                                                        StWeight = StWeight + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 17]);
                                                        SCrap = SCrap + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 18]);
                                                        TotalWeight = TotalWeight + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 19]);
                                                    }
                                                    else
                                                    {
                                                        Double Weight = Convert.ToDouble((SW.SWGet_Name("Weight", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(Found.Rows[j]["ItemCode"]))));
                                                        Double Qty = Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 15]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 16]);
                                                        GridItemTrans[GridItemTrans.Rows - 1, 17] = Math.Round(Weight * Qty,4).ToString("F3");
                                                        StWeight = StWeight+ Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 17]);
                                                        Double ScrapWeight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(Found.Rows[j]["ItemCode"])));
                                                        GridItemTrans[GridItemTrans.Rows - 1, 18] =Math.Round( (Prodqty * ScrapWeight),4).ToString("F3");
                                                        SCrap = SCrap+ Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 18]);
                                                        GridItemTrans[GridItemTrans.Rows - 1, 19] = Math.Round((Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 17]) + Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 18])), 4).ToString("F3");
                                                        TotalWeight = TotalWeight+ Convert.ToDouble(GridItemTrans[GridItemTrans.Rows - 1, 19]);
                                                    }

                                                }
                                            }
                                            if (Convert.ToString(GridItemTrans[GridItemTrans.Rows - 1, 18]) == "" )
                                            {
                                                GridItemTrans[GridItemTrans.Rows - 1, 18] = "0.000";
                                            }
                                            if (Convert.ToString(GridItemTrans[GridItemTrans.Rows - 1, 19]) == "")
                                            {
                                                GridItemTrans[GridItemTrans.Rows - 1, 19] = "0.000";
                                            }
                                            if (Convert.ToString(GridItemTrans[GridItemTrans.Rows - 1, 17]) == "")
                                            {
                                                GridItemTrans[GridItemTrans.Rows - 1, 17] = "0.000";
                                            }
                                        }

                                       

                                 
                                
                                }
                            }


                        }

                     

                      
                    }



                    GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GridItemTrans.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                    GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, GridItemTrans.Cols - 1, true);
                    GridItemTrans.set_RowHeight(1, 36);
                    GridItemTrans.set_RowHeight(0, 36);

                    GridItemTrans.Rows = GridItemTrans.Rows + 1;
                    GridItemTrans.set_IsSubtotal(GridItemTrans.Rows - 1, true);
                    GridItemTrans.set_RowOutlineLevel(GridItemTrans.Rows - 1, 0);
                    GridItemTrans[GridItemTrans.Rows - 1, 0] = "Total:";
                    //GridItemTrans[GridItemTrans.Rows - 1, 7] = Math.Round(Totaljobcardqty,4);
                    GridItemTrans[GridItemTrans.Rows - 1, 16] = Math.Round(RejectionQty,4);
                    //GridItemTrans[GridItemTrans.Rows - 1, 19] = Math.Round(PendingQty,4);
                    GridItemTrans[GridItemTrans.Rows - 1, 17] = Math.Round(StWeight,4);
                    GridItemTrans[GridItemTrans.Rows - 1, 18] = Math.Round(SCrap,4);
                    GridItemTrans[GridItemTrans.Rows - 1, 19] = Math.Round(TotalWeight,4);
                    GridItemTrans[GridItemTrans.Rows - 1, 15] = Math.Round(stockQty,4);


                    GridItemTrans.AllowFreezing = AllowFreezingEnum.Both;

                    GridItemTrans.AutoSizeRows();
                    GridItemTrans.AutoSizeCols();
                    GridItemTrans.AllowEditing = false;

                   /// GridItemTrans.set_ColHidden(19,true);

                    this.Cursor = Cursors.Default;
                   
                  ///  SW.SWRowHeaderNocomp(GridItemTrans);
                    progressBar1.Visible = false;
                    ///sharmi
                    for (int i = 21; i <= 21; i++)
                    {
                        GridItemTrans.set_ColHidden(i, true);
                    }

                    
                }
                else 
                {
                    MessageBox.Show("Records Not Available", SW.strCompanyName);
                    progressBar1.Visible = false;
                    return;
                }
            }

    
           
        }

        private void Num()
        {
            int percent = (int)(((double)progressBar1.Value / (double)progressBar1.Maximum) * 100);
            //progressBar1.Refresh();
            progressBar1.CreateGraphics().DrawString(percent.ToString() + "%",
                                                     new Font("Bodoni MT", (float)10, FontStyle.Regular),
                                                     Brushes.Black,
                                                     new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));
        }

        private void TxtItemName_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Enter_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                        FrmV.Show(this);

                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }

                    e.Handled = true;
                    TxtItemCode.Clear();
                    TxtItemName.Clear();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                TxtItemName.Clear();
                TxtItemCode.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_Leave_1(object sender, EventArgs e)
        {
            try
            {
                Lblhp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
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

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Leave(object sender, EventArgs e)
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

       

        private void CmbReportType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbReportType_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }


        private void TxtItemName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void button2_Click(object sender, EventArgs e)
        {
             
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    
                    GridItemTrans.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
             
        }

        private void TxtMain_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_Enter(object sender, EventArgs e)
        {
            
        }

        private void TxtMain_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtMain.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("MainGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtMain.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtMain_Leave(object sender, EventArgs e)
        {
            
        }

        private void TxtSub_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SubGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    TxtSub.Clear();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSub_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);
                    e.Handled = true;
                }
                TxtSub.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMain_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtSub_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
        {
             
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {

        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtItemName.Clear();
            TxtItemCode.Clear();
            TxtLocCode.Clear();
            TxtLocName.Clear();
            TxtMain.Clear();
            TxtSub.Clear();
            txtPartName.Clear();
          
            GridItemTrans.Rows = 1;
            GridItemTrans.FixedRows = 1;
            GridItemTrans.Cols = 1;
            progressBar1.Visible = false;
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
        }

        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {
             
        }
        private void CmbMainGroup()
        {
            
        }

        private void ChkListMainGroup_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void txtPartName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (TxtLocCode.Text == "")
                {
                    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    TxtLocCode.Focus();
                }
                else
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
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

        private void txtPartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    if (TxtLocCode.Text == "")
                    {
                        MessageBox.Show("Select The Location Code", SW.strCompanyName);
                        TxtLocCode.Focus();
                    }

                    else
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Jobcard Status");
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



            
      