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
    public partial class OverallTransactionItemwiseTracking : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        System.Data.DataTable Dt = new System.Data.DataTable();
        System.Data.DataTable DtProcess = new System.Data.DataTable();
        System.Data.DataTable DtProcess1 = new System.Data.DataTable();
        System.Data.DataTable DtProcess2 = new System.Data.DataTable();
        System.Data.DataTable DtProcess3 = new System.Data.DataTable();
        System.Data.DataTable DtProcess4 = new System.Data.DataTable();
        System.Data.DataTable DtProcess5 = new System.Data.DataTable();
        System.Data.DataTable DtProcess6 = new System.Data.DataTable();
        System.Data.DataTable DtProcess7 = new System.Data.DataTable();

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

        public OverallTransactionItemwiseTracking()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                check();
                SW.SWRowHeaderNocomp(GridItemTransOld);
                CmbMainGroup();
                ChkCat.Checked = true;
                TxtLocCode.Focus();
                if (TxtLocCode.Text == "")
                {
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                }
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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
                             SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from tbl_itemhd  where 1=1  ", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                             break;

                    case "MainGroup":
                       
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from viwOverAllStkRpt a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text == "")                            
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from viwOverAllStkRpt a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from viwOverAllStkRpt a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode  and a.Locationcode='" + TxtLocCode.Text + "' and a.SubGroup='" + TxtSub.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,b.MainGroupName from ViwGroupRep a,Tbl_MainGroup b  where a.MainGroup=b.MainGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.SubGroup='" + TxtSub.Text + "'", "MainGroup", "a.MainGroup", "b.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                       
                        break;

                    case "SubGroup":
                        
                            if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from viwOverAllStkRpt a,Tbl_ItemSubGroup b,Tbl_MainGroup c   where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and  a.Locationcode='" + TxtLocCode.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text == "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from viwOverAllStkRpt a,Tbl_ItemSubGroup b,Tbl_MainGroup c where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text == "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from viwOverAllStkRpt a,Tbl_ItemSubGroup b,Tbl_MainGroup c  where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.MainGroup='" + TxtMain.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtItemCode.Text != "" && TxtMain.Text != "")
                            {
                                SW.SWComSearch("select DISTINCT a.MainGroup,c.MainGroupName,a.SubGroup,b.SubGroupName from viwOverAllStkRpt a,Tbl_ItemSubGroup b,Tbl_MainGroup c where a.MainGroup=c.MainGroupCode and a.SubGroup=b.SubGroupCode and a.Locationcode='" + TxtLocCode.Text + "' and a.Itemcode='" + TxtItemCode.Text + "' and a.MainGroup='" + TxtMain.Text + "'", "SubGroup", "a.MainGroup", "c.MainGroupName", this, "where", "Main Group", "MainGroup Name", "Desc", "a.SubGroup", "Sub Group", "b.SubGroupName", "SubGroup Name", "", "", "", "", "", "", "", 0, "");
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
                        TxtItemName.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.listvar;
                        DtProcess.Rows.Clear();
                        GridOverallTransactionItemwiseTracking.Rows = 1;
                        GridOverallTransactionItemwiseTracking.FixedRows = 1;
                        GridOverallTransactionItemwiseTracking.Cols = 1;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        DtProcess.Rows.Clear();
                        GridOverallTransactionItemwiseTracking.Rows = 1;
                        GridOverallTransactionItemwiseTracking.FixedRows = 1;
                        GridOverallTransactionItemwiseTracking.Cols = 1;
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

        private void check()
        {
            for (int i = 0; i < GrdSummary.Rows.Count -2; i++)
            {
                if (Convert.ToString(GrdSummary[i + 2, 16]) == "")
                {
                    GrdSummary[i + 2, 16] = "0.00";
                }
                if (Convert.ToString(GrdSummary[i + 2, 17]) == "")
                {
                    GrdSummary[i + 2, 17] = "0.00";
                }
                if (Convert.ToString(GrdSummary[i + 2, 18]) == "")
                {
                    GrdSummary[i + 2, 18] = "0.00";
                }
            }
        }
        private void Itemtrack()
        {
            progressBar1.Value = 1;
            progressBar1.Maximum = 100;
           // progressBar1.Visible = true;
            progressBar1.PerformStep();

            progressBar1.Value = 15;
            progressBar1.CreateGraphics().DrawString(15 + "%", new Font("Bodoni MT", (float)10, FontStyle.Regular), Brushes.Black, new PointF(progressBar1.Width / 2 - 10, progressBar1.Height / 2 - 7));


            ///add Combo MainGroup//
            DtDatas = new DataTable();
            DRows = null;
            DtAllocate = new DataTable();
            DtDatas.Columns.Add(new DataColumn("MainGroupName", typeof(String)));


            for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
            {
                if (ChkListMainGroup.GetItemChecked(i))
                {
                    string str = (string)ChkListMainGroup.Items[i];
                    string str1 = SW.SWGet_Name("MainGroupCode", "Tbl_MainGroup", "MainGroupName", str);
                    DRows = DtDatas.NewRow();
                    DRows["MainGroupName"] = str1;
                    DtDatas.Rows.Add(DRows);
                    DtAllocate = DtDatas;
                }
                else
                {
                    string str = (string)ChkListMainGroup.Items[i];
                }
            }
            //DtProcess = BL.SelectOverAllItemStockTrack(TxtItemCode.Text, "", "", TxtLocCode.Text, "Process", DtAllocate);

            //if (DtProcess.Rows.Count > 0)
            //{

                //GridOverallTransactionItemwiseTracking.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                //GridOverallTransactionItemwiseTracking.Rows = 3;
                //GridOverallTransactionItemwiseTracking.FixedRows = 3;
                //GridOverallTransactionItemwiseTracking.Cols = 19;

                /////  GridItemTrans.WordWrap = true;
                /////    GridItemTrans.set_ColWidth(2,125);

                //GridOverallTransactionItemwiseTracking.set_MergeRow(0, true);

                //for (int i = 4; i <= 11; i++)
                //{
                //    GridOverallTransactionItemwiseTracking[0, i] = "Unit-3";
                //    GridOverallTransactionItemwiseTracking.set_MergeCol(i, true);
                //}

                //for (int i = 12; i <= 16; i++)
                //{
                //    GridOverallTransactionItemwiseTracking[0, i] = "Unit-4";
                //    GridOverallTransactionItemwiseTracking.set_MergeCol(i, true);
                //}

                //for (int i = 17; i <= 18; i++)
                //{
                //    GridOverallTransactionItemwiseTracking[0, i] = "Total Qty";
                //    GridOverallTransactionItemwiseTracking.set_MergeCol(i, true);
                //}

                //GridOverallTransactionItemwiseTracking[1, 1] = "Item Code";
                //GridOverallTransactionItemwiseTracking[1, 3] = "Item Name";
                //GridOverallTransactionItemwiseTracking[1, 2] = "Customer PartNo";

                //GridOverallTransactionItemwiseTracking[1, 4] = "Main Stock";
                //GridOverallTransactionItemwiseTracking[1, 5] = "Issue Stock";
                //GridOverallTransactionItemwiseTracking[1, 6] = "Part Stock";
                //GridOverallTransactionItemwiseTracking[1, 7] = "SC Stock";
                //GridOverallTransactionItemwiseTracking[1, 8] = "Scrap Stock";
                //GridOverallTransactionItemwiseTracking[1, 9] = "Rework Stock";
                //GridOverallTransactionItemwiseTracking[1, 10] = "ReturnToParty Stock";
                //GridOverallTransactionItemwiseTracking[1, 11] = "Customer Stock";

                //GridOverallTransactionItemwiseTracking[1, 12] = "Supplier Insp Pending";
                //GridOverallTransactionItemwiseTracking[1, 13] = "Inward Pending";
                //GridOverallTransactionItemwiseTracking[1, 14] = "LineReturn Insp Pending";
                //GridOverallTransactionItemwiseTracking[1, 15] = "Subcontractor Pending";
                //GridOverallTransactionItemwiseTracking[1, 16] = "Returnable Dc Pending";

                //GridOverallTransactionItemwiseTracking[1, 17] = "Stock Location Total";
                //GridOverallTransactionItemwiseTracking[1, 18] = "Pending Location Total";



                //progressBar1.Maximum = DtProcess.Rows.Count;


                //for (int i = 0; i < DtProcess.Rows.Count; i++)
                //{


                //    GridOverallTransactionItemwiseTracking.Rows += 1;
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 1] = DtProcess.Rows[i]["Itemcode"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 3] = DtProcess.Rows[i]["ItemName"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 2] = DtProcess.Rows[i]["CustomerPartNo"];


                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 4] = DtProcess.Rows[i]["MainStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 5] = DtProcess.Rows[i]["IssStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 6] = DtProcess.Rows[i]["PartStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 7] = DtProcess.Rows[i]["ScStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 8] = DtProcess.Rows[i]["ScrapStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 9] = DtProcess.Rows[i]["RWStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 10] = DtProcess.Rows[i]["PartyStk"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 11] = DtProcess.Rows[i]["CustomerStock"];

                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 12] = DtProcess.Rows[i]["SupinsPnd"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 13] = DtProcess.Rows[i]["MainStPnd"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 14] = DtProcess.Rows[i]["LineRetInsPnd"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 15] = DtProcess.Rows[i]["SCPnd"];
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 16] = DtProcess.Rows[i]["RetGrnPnd"];

                //    double stkqty = Convert.ToDouble(DtProcess.Rows[i]["MainStk"]) + Convert.ToDouble(DtProcess.Rows[i]["IssStk"]) + Convert.ToDouble(DtProcess.Rows[i]["PartStk"]) + Convert.ToDouble(DtProcess.Rows[i]["ScStk"]) + Convert.ToDouble(DtProcess.Rows[i]["ScrapStk"]) + Convert.ToDouble(DtProcess.Rows[i]["PartyStk"]) + Convert.ToDouble(DtProcess.Rows[i]["RWStk"]) + Convert.ToDouble(DtProcess.Rows[i]["CustomerStock"]);
                //    double PndQty = Convert.ToDouble(DtProcess.Rows[i]["SupinsPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["MainStPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["LineRetInsPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["SCPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["RetGrnPnd"]);
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 17] = Convert.ToDouble(stkqty);
                //    GridOverallTransactionItemwiseTracking[GridOverallTransactionItemwiseTracking.Rows - 1, 18] = Convert.ToDouble(PndQty);
                //    progressBar1.Value = i;
                //    Num();
                //}
                //GridOverallTransactionItemwiseTracking.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GridOverallTransactionItemwiseTracking.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                //GridOverallTransactionItemwiseTracking.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, GridOverallTransactionItemwiseTracking.Cols - 1, true);
                ////GridItemTrans.set_RowHeight(1, 36);
                ////GridItemTrans.set_RowHeight(0, 36);
                Cursor.Current = Cursors.WaitCursor;
                C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                cc2.BackColor = Color.LightCyan;

                C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                cc3.BackColor = Color.LightSkyBlue;

                C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor8");
                cc3.ForeColor = Color.DeepPink;

                C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                cc4.BackColor = Color.Silver;

                C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor7");
                cc5.BackColor = Color.Pink;

                GrdSummary.DataSource = null;
                GrdSummary.Rows.Count = 2;
                GrdSummary.Rows.Fixed = 2;
                GrdSummary.Cols.Count = 58;
                GrdSummary[0, 0] = "SL.No";
                GrdSummary[1, 0] = "SL NO";
                GrdSummary[0, 1] = "ItemWise Opening";
                GrdSummary[1, 1] = "Location Code";
                GrdSummary[0, 2] = "ItemWise Opening";
                GrdSummary[1, 2] = "Item Code";
                GrdSummary[0, 3] = "ItemWise Opening";
                GrdSummary[1, 3] = "Opening Qty";

                GrdSummary[0, 4] = "Suppiler Grn";
                GrdSummary[1, 4] = "Location Code";
                GrdSummary[0, 5] = "Suppiler Grn";
                GrdSummary[1, 5] = "Grn No";
                GrdSummary[0, 6] = "Suppiler Grn";
                GrdSummary[1, 6] = "Grn Date";
                GrdSummary[0, 7] = "Suppiler Grn";
                GrdSummary[1, 7] = "Item Code";
                GrdSummary[0, 8] = "Suppiler Grn";
                GrdSummary[1, 8] = "Item Name";
                GrdSummary[0, 9] = "Suppiler Grn";
                GrdSummary[1, 9] = "Customer PartNo";
                GrdSummary[0, 10] = "Suppiler Grn";
                GrdSummary[1, 10] = "Supplier Code";
                GrdSummary[0, 11] = "Suppiler Grn";
                GrdSummary[1, 11] = "Qty";
                GrdSummary[0, 12] = "Suppiler Grn";
                GrdSummary[1, 12] = "Uom";

                GrdSummary[0, 13] = "Supplier Inspection";
                GrdSummary[1, 13] = "Location Code";
                GrdSummary[0, 14] = "Supplier Inspection";
                GrdSummary[1, 14] = "Insp No";
                GrdSummary[0, 15] = "Supplier Inspection";
                GrdSummary[1, 15] = "Insp Date";
                GrdSummary[0, 16] = "Supplier Inspection";
                GrdSummary[1, 16] = "Grn No";
                GrdSummary[0, 17] = "Supplier Inspection";
                GrdSummary[1, 17] = "Supplier Code";
                GrdSummary[0, 18] = "Supplier Inspection";
                GrdSummary[1, 18] = "Item Code";
                GrdSummary[0, 19] = "Supplier Inspection";
                GrdSummary[1, 19] = "Customer PartNo";
                GrdSummary[0, 20] = "Supplier Inspection";
                GrdSummary[1, 20] = "Insp Qty";
                GrdSummary[0, 21] = "Supplier Inspection";
                GrdSummary[1, 21] = "Uom";



                GrdSummary[0, 22] = "Store Inward";
                GrdSummary[1, 22] = "Location Code";
                GrdSummary[0, 23] = "Store Inward";
                GrdSummary[1, 23] = "Store Inward No";
                GrdSummary[0, 24] = "Store Inward";
                GrdSummary[1, 24] = "Store Inward Date";
                GrdSummary[0, 25] = "Store Inward";
                GrdSummary[1, 25] = "Insp No";
                GrdSummary[0, 26] = "Store Inward";
                GrdSummary[1, 26] = "Supplier Code";
                GrdSummary[0, 27] = "Store Inward";
                GrdSummary[1, 27] = "Item Code";
                GrdSummary[0, 28] = "Store Inward";
                GrdSummary[1, 28] = "Qty";
                GrdSummary[0, 29] = "Store Inward";
                GrdSummary[1, 29] = "Uom";


                GrdSummary[0, 30] = "Stock Outward";
                GrdSummary[1, 30] = "Location Code";
                GrdSummary[0, 31] = "Stock Outward";
                GrdSummary[1, 31] = "Branch Code";
                GrdSummary[0, 32] = "Stock Outward";
                GrdSummary[1, 32] = "Process Type";
                GrdSummary[0, 33] = "Stock Outward";
                GrdSummary[1, 33] = "Stock Type";
                GrdSummary[0, 34] = "Stock Outward";
                GrdSummary[1, 34] = "Stock Outward No";
                GrdSummary[0, 35] = "Stock Outward";
                GrdSummary[1, 35] = "Stock Outward Date";
                GrdSummary[0, 36] = "Stock Outward";
                GrdSummary[1, 36] = "JobCard No";
                GrdSummary[0, 37] = "Stock Outward";
                GrdSummary[1, 37] = "Item Code";
                GrdSummary[0, 38] = "Stock Outward";
                GrdSummary[1, 38] = "Item Name";
                GrdSummary[0, 39] = "Stock Outward";
                GrdSummary[1, 39] = "Customer Part No";
                GrdSummary[0, 40] = "Stock Outward";
                GrdSummary[1, 40] = "Qty";
                GrdSummary[0, 41] = "Stock Outward";
                GrdSummary[1, 41] = "Uom";



                GrdSummary[0, 42] = "ItemWise Opening";
                GrdSummary[1, 42] = "Location Code";
                GrdSummary[0, 43] = "ItemWise Opening";
                GrdSummary[1, 43] = "Item Code";
                GrdSummary[0, 44] = "ItemWise Opening";
                GrdSummary[1, 44] = "Opening Qty";


                GrdSummary[0, 45] = "Stock Inward";
                GrdSummary[1, 45] = "Location Code";
                GrdSummary[0, 46] = "Stock Inward";
                GrdSummary[1, 46] = "Branch Code";
                GrdSummary[0, 47] = "Stock Inward";
                GrdSummary[1, 47] = "Process Type";
                GrdSummary[0, 48] = "Stock Inward";
                GrdSummary[1, 48] = "Stock Type";
                GrdSummary[0, 49] = "Stock Inward";
                GrdSummary[1, 49] = "Stock Inward No";
                GrdSummary[0, 50] = "Stock Inward";
                GrdSummary[1, 50] = "Stock Inward Date";
                GrdSummary[0, 51] = "Stock Inward";
                GrdSummary[1, 51] = "JobCard No";
                GrdSummary[0, 52] = "Stock Inward";
                GrdSummary[1, 52] = "Item Code";
                GrdSummary[0, 53] = "Stock Inward";
                GrdSummary[1, 53] = "Item Name";
                GrdSummary[0, 54] = "Stock Inward";
                GrdSummary[1, 54] = "Customer Part No";
                GrdSummary[0, 55] = "Stock Inward";
                GrdSummary[1, 55] = "Qty";
                GrdSummary[0, 56] = "Stock Inward";
                GrdSummary[1, 56] = "Uom";

                GrdSummary[0, 57] = "Consumption";
                GrdSummary[1, 57] = "Qty";


               GrdSummary.Rows.Add();
               Double a = 0.00; Double a1 = 0.00; Double a2 = 0.00; Double a3 = 0.00; Double a4 = 0.00; Double a5 = 0.00; Double a6 = 0.00; Double a7 = 0.00; 
                DtProcess = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "ItemWise Opening", "");
                if (DtProcess.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess.Rows.Count; i++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        GrdSummary[i + 2, 1] = DtProcess.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 2] = DtProcess.Rows[i]["ItemCode"];
                        GrdSummary[i + 2, 3] = DtProcess.Rows[i]["Quantity"];
                        a = a + Convert.ToDouble(DtProcess.Rows[i]["Quantity"]);

                        if (DtProcess.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();

                    }
                }
                DtProcess1 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "Suppiler Grn", "");
                if (DtProcess1.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess1.Rows.Count; i++)
                    {

                        Cursor.Current = Cursors.WaitCursor;
                        GrdSummary[i + 2, 4] = DtProcess1.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 5] = DtProcess1.Rows[i]["GrnNo"];
                        GrdSummary[i + 2, 6] = DtProcess1.Rows[i]["GrnDate"];
                        GrdSummary[i + 2, 7] = DtProcess1.Rows[i]["ItemCode"];
                        GrdSummary[i + 2, 8] = DtProcess1.Rows[i]["ItemName"];
                        GrdSummary[i + 2, 9] = DtProcess1.Rows[i]["CustomerPartNo"];
                        GrdSummary[i + 2, 10] = DtProcess1.Rows[i]["SupplierCode"];
                        GrdSummary[i + 2, 11] = DtProcess1.Rows[i]["Qty"];
                        GrdSummary[i + 2, 12] = DtProcess1.Rows[i]["Uom"];
                        a1 = a1 + Convert.ToDouble(DtProcess1.Rows[i]["Qty"]);
                        if (DtProcess1.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }
                }
                DtProcess2 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "Suppiler Inspection", "");
                if (DtProcess2.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess2.Rows.Count; i++)
                    {

                        Cursor.Current = Cursors.WaitCursor;
                        GrdSummary[i + 2, 13] = DtProcess2.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 14] = DtProcess2.Rows[i]["InspNo"];
                        GrdSummary[i + 2, 15] = DtProcess2.Rows[i]["InspDt"];
                        GrdSummary[i + 2, 16] = DtProcess2.Rows[i]["GRNNo"];
                        GrdSummary[i + 2, 17] = DtProcess2.Rows[i]["SuppCode"];
                        GrdSummary[i + 2, 18] = DtProcess2.Rows[i]["ItemCode"];
                        GrdSummary[i + 2, 19] = DtProcess2.Rows[i]["CustomerPartNo"];
                        GrdSummary[i + 2, 20] = DtProcess2.Rows[i]["Qty"];
                        GrdSummary[i + 2, 21] = DtProcess2.Rows[i]["uom"];
                        a2 = a2 + Convert.ToDouble(DtProcess2.Rows[i]["Qty"]);

                        if (DtProcess2.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }
                }
                DtProcess3 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "Store Inward", "");
                if (DtProcess3.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess3.Rows.Count; i++)
                    {
                        Cursor.Current = Cursors.WaitCursor;
                        GrdSummary[i + 2, 22] = DtProcess3.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 23] =DtProcess3.Rows[i]["StoreInwardNo"];
                        GrdSummary[i + 2, 24] =DtProcess3.Rows[i]["StoreInwardDate"];
                        GrdSummary[i + 2, 25] =DtProcess3.Rows[i]["InspectionNo"];
                        GrdSummary[i + 2, 26] =DtProcess3.Rows[i]["VendorCode"];
                        GrdSummary[i + 2, 27] =DtProcess3.Rows[i]["ItemCode"];
                        GrdSummary[i + 2, 28] =DtProcess3.Rows[i]["Qty"];
                        GrdSummary[i + 2, 29] =DtProcess3.Rows[i]["Uom"];
                        a3 = a3 + Convert.ToDouble(DtProcess3.Rows[i]["Qty"]);

                        if (DtProcess3.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }
                }
                DtProcess4 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "Stock Outward", "");
                if (DtProcess4.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess4.Rows.Count; i++)
                    {
                        GrdSummary[i + 2, 30] = DtProcess4.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 31] = DtProcess4.Rows[i]["BranchCode"];
                        GrdSummary[i + 2, 32] = DtProcess4.Rows[i]["ProcessType"];
                        GrdSummary[i + 2, 33] = DtProcess4.Rows[i]["StockType"];
                        GrdSummary[i + 2, 34] = DtProcess4.Rows[i]["OutwardNo"];
                        GrdSummary[i + 2, 35] = DtProcess4.Rows[i]["OutwardDate"];
                        GrdSummary[i + 2, 36] = DtProcess4.Rows[i]["JobCardNo"];
                        GrdSummary[i + 2, 37] = DtProcess4.Rows[i]["ItemCode"];
                        GrdSummary[i + 2, 38] = DtProcess4.Rows[i]["ItemName"];
                        GrdSummary[i + 2, 39] = DtProcess4.Rows[i]["Customerpartno"];
                        GrdSummary[i + 2, 40] = DtProcess4.Rows[i]["Qty"];
                        GrdSummary[i + 2, 41] = DtProcess4.Rows[i]["uom"];
                        a4 = a4 + Convert.ToDouble(DtProcess4.Rows[i]["Qty"]);

                        if (DtProcess4.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }
                }
                DtProcess5 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "ItemWise Opening", "");
                if (DtProcess5.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess5.Rows.Count; i++)
                    {


                        GrdSummary[i + 2, 42] = DtProcess5.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 43] = DtProcess5.Rows[i]["ItemCode"];
                        GrdSummary[i + 2, 44] = DtProcess5.Rows[i]["Quantity"];
                        a5 = a5 + Convert.ToDouble(DtProcess5.Rows[i]["Quantity"]);



                        if (DtProcess5.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }
                }



                DtProcess6 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "Stock Inward", "");
                if (DtProcess6.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess6.Rows.Count; i++)
                    {
                        GrdSummary[i + 2, 45] = DtProcess6.Rows[i]["LocationCode"];
                        GrdSummary[i + 2, 46] = DtProcess6.Rows[i]["BranchCode"];
                        GrdSummary[i + 2, 47] = DtProcess6.Rows[i]["ProcessType"];
                        GrdSummary[i + 2, 48] = DtProcess6.Rows[i]["StockType"];
                        GrdSummary[i + 2, 49] = DtProcess6.Rows[i]["STInwardNo"];
                        GrdSummary[i + 2, 50] = DtProcess6.Rows[i]["STInwardDate"];
                        GrdSummary[i + 2, 51] = DtProcess6.Rows[i]["JobCardNo"];
                        GrdSummary[i + 2, 52] = DtProcess6.Rows[i]["retitemcode"];
                        GrdSummary[i + 2, 53] = DtProcess6.Rows[i]["ItemName"];
                        GrdSummary[i + 2, 54] = DtProcess6.Rows[i]["CustomerPartNo"];
                        GrdSummary[i + 2, 55] = DtProcess6.Rows[i]["QTY"];
                        GrdSummary[i + 2, 56] = DtProcess6.Rows[i]["UOM"];
                        a6 = a6 + Convert.ToDouble(DtProcess6.Rows[i]["QTY"]);


                        if (DtProcess6.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }
                }

                DtProcess7 = BL.SelectOverAllItemStockTrack1(TxtItemCode.Text, "", "", TxtLocCode.Text, "Stock Inward", "");
                if (DtProcess7.Rows.Count > 0)
                {
                    for (int i = 0; i < DtProcess7.Rows.Count; i++)
                    {



                        GrdSummary[i + 2, 57] = "";



                        if (DtProcess7.Rows.Count > GrdSummary.Rows.Count - 2)
                            GrdSummary.Rows.Add();


                    }

                }

                this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor4"];

                this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor5"];

                this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[21].Style = this.GrdSummary.Styles["ColumnColor6"];

                this.GrdSummary.Cols[22].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[23].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[24].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[25].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[26].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[27].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[28].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[29].Style = this.GrdSummary.Styles["ColumnColor7"];

                this.GrdSummary.Cols[30].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[31].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[32].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[33].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[34].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[35].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[36].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[37].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[38].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[39].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[40].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[41].Style = this.GrdSummary.Styles["ColumnColor4"];

                this.GrdSummary.Cols[42].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[43].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[44].Style = this.GrdSummary.Styles["ColumnColor5"];

                this.GrdSummary.Cols[45].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[46].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[47].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[48].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[49].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[50].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[51].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[52].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[53].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[54].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[55].Style = this.GrdSummary.Styles["ColumnColor6"];
                this.GrdSummary.Cols[56].Style = this.GrdSummary.Styles["ColumnColor6"];

                this.GrdSummary.Cols[57].Style = this.GrdSummary.Styles["ColumnColor7"];



                GrdSummary.AllowMerging = AllowMergingEnum.Free;

                GrdSummary.Rows[0].AllowMerging = true;
                GrdSummary.Rows[1].AllowMerging = true;
                GrdSummary.Rows[2].AllowMerging = true;
                GrdSummary.Cols[0].AllowMerging = true;
                GrdSummary.Cols[1].AllowMerging = true;
                GrdSummary.Cols[2].AllowMerging = true;
                GrdSummary.Cols[3].AllowMerging = true;
                GrdSummary.Cols[4].AllowMerging = true;
                GrdSummary.Cols[5].AllowMerging = true;
                GrdSummary.Cols[6].AllowMerging = true;
                GrdSummary.Cols[7].AllowMerging = true;
                GrdSummary.Cols[8].AllowMerging = true;
                GrdSummary.Cols[9].AllowMerging = true;
                GrdSummary.Cols[10].AllowMerging = true;
                GrdSummary.Cols[13].AllowMerging = true;
                GrdSummary.Cols[14].AllowMerging = true;
                GrdSummary.Cols[11].AllowMerging = true;
                GrdSummary.Cols[12].AllowMerging = true;
                GrdSummary.Cols[13].AllowMerging = true;
                GrdSummary.Cols[14].AllowMerging = true;
                GrdSummary.Cols[15].AllowMerging = true;
                GrdSummary.Cols[16].AllowMerging = true;
                GrdSummary.Cols[17].AllowMerging = true;
                GrdSummary.Cols[18].AllowMerging = true;
                GrdSummary.Cols[19].AllowMerging = true;
                GrdSummary.Cols[20].AllowMerging = true;
                GrdSummary.Cols[21].AllowMerging = true;

                GrdSummary.Cols[22].AllowMerging = true;
                GrdSummary.Cols[23].AllowMerging = true;
                GrdSummary.Cols[24].AllowMerging = true;
                GrdSummary.Cols[25].AllowMerging = true;
                GrdSummary.Cols[26].AllowMerging = true;
                GrdSummary.Cols[27].AllowMerging = true;
                GrdSummary.Cols[28].AllowMerging = true;
                GrdSummary.Cols[29].AllowMerging = true;
                GrdSummary.Cols[30].AllowMerging = true;

                GrdSummary.Cols[31].AllowMerging = true;
                GrdSummary.Cols[32].AllowMerging = true;
                GrdSummary.Cols[33].AllowMerging = true;
                GrdSummary.Cols[34].AllowMerging = true;
                GrdSummary.Cols[35].AllowMerging = true;
                GrdSummary.Cols[36].AllowMerging = true;
                GrdSummary.Cols[37].AllowMerging = true;
                GrdSummary.Cols[38].AllowMerging = true;
                GrdSummary.Cols[39].AllowMerging = true;

                GrdSummary.Cols[40].AllowMerging = true;
                GrdSummary.Cols[41].AllowMerging = true;
                GrdSummary.Cols[42].AllowMerging = true;
                GrdSummary.Cols[43].AllowMerging = true;
                GrdSummary.Cols[44].AllowMerging = true;
                GrdSummary.Cols[45].AllowMerging = true;
                GrdSummary.Cols[46].AllowMerging = true;
                GrdSummary.Cols[47].AllowMerging = true;
                GrdSummary.Cols[48].AllowMerging = true;

                GrdSummary.Cols[49].AllowMerging = true;

                GrdSummary.Cols[50].AllowMerging = true;
                GrdSummary.Cols[51].AllowMerging = true;
                GrdSummary.Cols[52].AllowMerging = true;
                GrdSummary.Cols[53].AllowMerging = true;
                GrdSummary.Cols[54].AllowMerging = true;
                GrdSummary.Cols[55].AllowMerging = true;

                GrdSummary.Cols[56].AllowMerging = true;
                GrdSummary.Cols[57].AllowMerging = true;
              

                GrdSummary.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                GrdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                cc1.BackColor = Color.Red;
                cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                SW.SWRowHeaderNoComp(GrdSummary);
                GrdSummary.AutoSizeCols();
                //Cursor.Current = Cursors.Default;
                GrdSummary.Rows.Add();
                int c1 = GrdSummary.Rows.Count;
                GrdSummary[c1 - 1, 0] = "Total";
                GrdSummary[c1 - 1, 3] = Convert.ToDouble(a).ToString("F2");
                GrdSummary[c1 - 1, 11] = Convert.ToDouble(a1).ToString("F2");
                GrdSummary[c1 - 1, 20] = Convert.ToDouble(a2).ToString("F2");
                GrdSummary[c1 - 1, 28] = Convert.ToDouble(a3).ToString("F2");
                GrdSummary[c1 - 1, 40] = Convert.ToDouble(a4).ToString("F2");
                GrdSummary[c1 - 1, 44] = Convert.ToDouble(a5).ToString("F2");
                GrdSummary[c1 - 1, 55] = Convert.ToDouble(a6).ToString("F2");
             
         
        }


        private void ItemtrackDate()
        {
            DtDatas = new DataTable();
            DRows = null;
            DtAllocate = new DataTable();
            DtDatas.Columns.Add(new DataColumn("MainGroupName", typeof(String)));


            for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
            {
                if (ChkListMainGroup.GetItemChecked(i))
                {
                    string str = (string)ChkListMainGroup.Items[i];
                    string str1 = SW.SWGet_Name("MainGroupCode", "Tbl_MainGroup", "MainGroupName", str);
                    DRows = DtDatas.NewRow();
                    DRows["MainGroupName"] = str1;
                    DtDatas.Rows.Add(DRows);
                    DtAllocate = DtDatas;
                }
                else
                {
                    string str = (string)ChkListMainGroup.Items[i];
                }
            }

         
                Cursor.Current = Cursors.WaitCursor;
                C1.Win.C1FlexGrid.CellStyle cc2 = this.GrdSummary.Styles.Add("ColumnColor4");
                cc2.BackColor = Color.LightCyan;

                C1.Win.C1FlexGrid.CellStyle cc3 = this.GrdSummary.Styles.Add("ColumnColor5");
                cc3.BackColor = Color.LightSkyBlue;

                C1.Win.C1FlexGrid.CellStyle cc7 = this.GrdSummary.Styles.Add("ColumnColor8");
                cc3.ForeColor = Color.DeepPink;

                C1.Win.C1FlexGrid.CellStyle cc4 = this.GrdSummary.Styles.Add("ColumnColor6");
                cc4.BackColor = Color.Silver;

                C1.Win.C1FlexGrid.CellStyle cc5 = this.GrdSummary.Styles.Add("ColumnColor7");
                cc5.BackColor = Color.Pink;

                GrdSummary.DataSource = null;
                GrdSummary.Rows.Count = 2;
                GrdSummary.Rows.Fixed = 2;
                GrdSummary.Cols.Count = 21;
                GrdSummary.Cols.Frozen = 5;
                GrdSummary[0, 0] = "Cumulative";
                GrdSummary[1, 0] = "SL NO";
                GrdSummary[0, 1] = "Cumulative";
                GrdSummary[1, 1] = "Item Code";
                GrdSummary[0, 2] = "Cumulative";
                GrdSummary[1, 2] = "Item Name";
                GrdSummary[0, 3] = "Cumulative";
                GrdSummary[1, 3] = "Customer PartNo";
                GrdSummary[0, 4] = "Cumulative";
                GrdSummary[1, 4] = "Uom";
                GrdSummary[0, 5] = "Cumulative For Unit-3";
                GrdSummary[1, 5] = "Opening Qty";
                GrdSummary[0, 6] = "Cumulative For Unit-3";
                GrdSummary[1, 6] = "Grn Qty";
                GrdSummary[0, 7] = "Cumulative For Unit-3";
                GrdSummary[1, 7] = "Insp Qty";
                GrdSummary[0, 8] = "Cumulative For Unit-3";
                GrdSummary[1, 8] = "Accepted Qty";
                GrdSummary[0, 9] = "Cumulative For Unit-3";
                GrdSummary[1, 9] = "Rej Qty";
                GrdSummary[0, 10] = "Cumulative For Unit-3";
                GrdSummary[1, 10] = "Store Inward Qty";
                GrdSummary[0, 11] = "Cumulative For Unit-3";
                GrdSummary[1, 11] = "Stk Outward Qty";
                GrdSummary[0, 12] = "Cumulative For Unit-3";
                GrdSummary[1, 12] = "Closing Qty";
                GrdSummary[0, 13] = "Cumulative For Unit-4";
                GrdSummary[1, 13] = "Opening Qty";
                GrdSummary[0, 14] = "Cumulative For Unit-4";
                GrdSummary[1, 14] = "Stock Inward Qty";
                GrdSummary[0, 15] = "Cumulative For Unit-4";
                GrdSummary[1, 15] = "ShortageQty";
                GrdSummary[0, 16] = "Cumulative For Unit-4";
                GrdSummary[1, 16] = "Despatch Qty";
                GrdSummary[0, 17] = "Cumulative For Unit-4";
                GrdSummary[1, 17] = "InPro Insp RejQty";
                GrdSummary[0, 18] = "Cumulative For Unit-4";
                GrdSummary[1, 18] = "Final Insp RejQty";
                GrdSummary[0, 19] = "Cumulative For Unit-4";
                GrdSummary[1, 19] = "Closing Qty";
                GrdSummary[0, 20] = "Cumulative For Unit-4";
                GrdSummary[1, 20] = "Current Aval Stock";


               GrdSummary.Rows.Add();
               Double a = 0.00; Double a1 = 0.00; Double a2 = 0.00; Double a3 = 0.00; Double a4 = 0.00; Double a5 = 0.00; Double a6 = 0.00; Double a7 = 0.00;
               Double a8 = 0.00; Double a9 = 0.00; Double a10 = 0.00; Double a11 = 0.00; Double a12 = 0.00; Double a13 = 0.00; Double a14 = 0.00; Double a15 = 0.00;
               Dt = BL.SelectOverAllItemStockTrack1(TxtItemName.Text, "", "", "", "Cumulative", "");
               if (Dt.Rows.Count > 0)
               {
                   for (int i = 0; i < Dt.Rows.Count; i++)
                   {
                       Cursor.Current = Cursors.WaitCursor;
                       GrdSummary[i + 2, 1] = Dt.Rows[i]["ItemCode"];
                       GrdSummary[i + 2, 2] = Dt.Rows[i]["ItemName"];
                       GrdSummary[i + 2, 3] = Dt.Rows[i]["Customerpartno"];
                       GrdSummary[i + 2, 4] = Dt.Rows[i]["UOM"];
                       GrdSummary[i + 2, 5] = Dt.Rows[i]["OpeningQty3"];
                       if (Dt.Rows[i]["OpeningQty3"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["OpeningQty3"]) > 0)
                       {
                           a = a + Convert.ToDouble(Dt.Rows[i]["OpeningQty3"]);
                       }
                       GrdSummary[i + 2, 6] = Dt.Rows[i]["GRNQty"];
                       if (Dt.Rows[i]["GRNQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["GRNQty"]) > 0)
                       {
                           a1 = a1 + Convert.ToDouble(Dt.Rows[i]["GRNQty"]);
                       }

                       GrdSummary[i + 2, 7] = Dt.Rows[i]["InspectionQty"];
                       if (Dt.Rows[i]["InspectionQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["InspectionQty"]) > 0)
                       {
                           a2 = a2 + Convert.ToDouble(Dt.Rows[i]["InspectionQty"]);
                       }
                       GrdSummary[i + 2, 8] = Dt.Rows[i]["AcceptedQty"];
                       if (Dt.Rows[i]["AcceptedQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["AcceptedQty"]) > 0)
                       {
                           a11 = a11 + Convert.ToDouble(Dt.Rows[i]["AcceptedQty"]);
                       }
                       GrdSummary[i + 2, 9] = Dt.Rows[i]["RejQty"];
                       if (Dt.Rows[i]["RejQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["RejQty"]) > 0)
                       {
                           a12 = a12 + Convert.ToDouble(Dt.Rows[i]["RejQty"]);
                       }

                       GrdSummary[i + 2, 10] = Dt.Rows[i]["StoreInwardQty"];
                       if (Dt.Rows[i]["StoreInwardQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["StoreInwardQty"]) > 0)
                       {
                           a3 = a3 + Convert.ToDouble(Dt.Rows[i]["StoreInwardQty"]);
                       }
                       GrdSummary[i + 2, 11] = Dt.Rows[i]["StockOutwardQty"];
                       if (Dt.Rows[i]["StockOutwardQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["StockOutwardQty"]) > 0)
                       {
                           a4 = a4 + Convert.ToDouble(Dt.Rows[i]["StockOutwardQty"]);
                       }

                       GrdSummary[i + 2, 12] = Dt.Rows[i]["BalanceQty"];
                       if (Dt.Rows[i]["BalanceQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["BalanceQty"]) > 0)
                       {
                           a7 = a7 + Convert.ToDouble(Dt.Rows[i]["BalanceQty"]);
                       }
                       GrdSummary[i + 2, 13] = Dt.Rows[i]["OpeningQty4"];
                       if (Dt.Rows[i]["OpeningQty4"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["OpeningQty4"]) > 0)
                       {
                           a5 = a5 + Convert.ToDouble(Dt.Rows[i]["OpeningQty4"]);
                       }

                       GrdSummary[i + 2, 14] = Dt.Rows[i]["StockInwardQty"];
                       if (Dt.Rows[i]["StockInwardQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["StockInwardQty"]) > 0)
                       {
                           a6 = a6 + Convert.ToDouble(Dt.Rows[i]["StockInwardQty"]);
                       }
                       GrdSummary[i + 2, 15] = Dt.Rows[i]["ShortageQty"];
                       if (Dt.Rows[i]["ShortageQty"] != DBNull.Value && Convert.ToDouble(Dt.Rows[i]["ShortageQty"]) > 0)
                       {
                           a15 = a15 + Convert.ToDouble(Dt.Rows[i]["ShortageQty"]);
                       }
                       GrdSummary.Cols[16].AllowEditing = true; // Make column 13 editable

                       double DespatchQty = 0;

                       // Retrieve value safely from grid
                       object cellValue = GrdSummary[i + 2, 16];

                       if (cellValue != null && cellValue != DBNull.Value && double.TryParse(cellValue.ToString(), out DespatchQty))
                       {
                           if (DespatchQty > 0)
                           {
                               a8 += DespatchQty;
                           }
                       }
                       double InproecssInspQty = 0;

                       // Retrieve value safely from grid
                       object cellValue1 = GrdSummary[i + 2, 17];

                       if (cellValue1 != null && cellValue1 != DBNull.Value && double.TryParse(cellValue1.ToString(), out InproecssInspQty))
                       {
                           if (InproecssInspQty > 0)
                           {
                               a14 += InproecssInspQty;
                           }
                       }
                       double FinalInspQty = 0;

                       // Retrieve value safely from grid
                       object cellValue2 = GrdSummary[i + 2, 18];

                       if (cellValue2 != null && cellValue2 != DBNull.Value && double.TryParse(cellValue2.ToString(), out FinalInspQty))
                       {
                           if (FinalInspQty > 0)
                           {
                               a13 += FinalInspQty;
                           }
                       }
                       Double OpenQty, StockInwardQty, DespatchQty1,InProInspQty,RejQty;
                       OpenQty = Convert.ToDouble(GrdSummary[i + 2, 13]);
                       StockInwardQty = Convert.ToDouble(GrdSummary[i + 2, 14]);
                       DespatchQty1 = Convert.ToDouble(GrdSummary[i + 2, 16]);
                       InProInspQty = Convert.ToDouble(GrdSummary[i + 2, 17]);
                       RejQty = Convert.ToDouble(GrdSummary[i + 2, 18]);
                      
                       GrdSummary[i + 2, 19] = ((((OpenQty + StockInwardQty) - DespatchQty1) - InProInspQty) - RejQty);
                       if (GrdSummary[i + 2, 19] != DBNull.Value && Convert.ToDouble(GrdSummary[i + 2, 19]) > 0)
                       {
                           a9 = a9 + Convert.ToDouble(GrdSummary[i + 2, 19]);
                       }

                       Double OverallStock = Convert.ToDouble(Dt.Rows[i]["BalanceQty"]) + Convert.ToDouble(GrdSummary[i + 2, 19]);
                       GrdSummary[i + 2, 20] = OverallStock;


                       //if (OverallStock != DBNull.Value && Convert.ToDouble(OverallStock) > 0)
                       //{
                           a10 = a10 + Convert.ToDouble(OverallStock);
                      // }
                       if (Dt.Rows.Count > GrdSummary.Rows.Count - 2)
                           GrdSummary.Rows.Add();
                   }
               }
                this.GrdSummary.Cols[1].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[2].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[3].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[4].Style = this.GrdSummary.Styles["ColumnColor4"];
                this.GrdSummary.Cols[5].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[6].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[7].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[8].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[9].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[10].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[11].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[12].Style = this.GrdSummary.Styles["ColumnColor5"];
                this.GrdSummary.Cols[13].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[14].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[15].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[16].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[17].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[18].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[19].Style = this.GrdSummary.Styles["ColumnColor7"];
                this.GrdSummary.Cols[20].Style = this.GrdSummary.Styles["ColumnColor7"];



                GrdSummary.AllowMerging = AllowMergingEnum.Free;

                GrdSummary.Rows[0].AllowMerging = true;
                GrdSummary.Rows[1].AllowMerging = true;
                GrdSummary.Rows[2].AllowMerging = false;
                GrdSummary.Cols[0].AllowMerging = true;
                GrdSummary.Cols[1].AllowMerging = true;
                GrdSummary.Cols[2].AllowMerging = true;
                GrdSummary.Cols[3].AllowMerging = true;
                GrdSummary.Cols[4].AllowMerging = true;
                GrdSummary.Cols[5].AllowMerging = true;
                GrdSummary.Cols[6].AllowMerging = true;
                GrdSummary.Cols[7].AllowMerging = true;
                GrdSummary.Cols[8].AllowMerging = true;
                GrdSummary.Cols[9].AllowMerging = true;
                GrdSummary.Cols[10].AllowMerging = true;
                GrdSummary.Cols[11].AllowMerging = true;
                GrdSummary.Cols[12].AllowMerging = true;
                GrdSummary.Cols[13].AllowMerging = true;
                GrdSummary.Cols[14].AllowMerging = true;
                GrdSummary.Cols[15].AllowMerging = true;
                GrdSummary.Cols[15].AllowMerging = true;
                GrdSummary.Cols[16].AllowMerging = true;
                GrdSummary.Cols[17].AllowMerging = true;
                GrdSummary.Cols[18].AllowMerging = true;
                GrdSummary.Cols[19].AllowMerging = true;
                GrdSummary.Cols[20].AllowMerging = true;




                GrdSummary.Cols[0].AllowEditing = false;
                GrdSummary.Cols[1].AllowEditing = false;
                GrdSummary.Cols[2].AllowEditing = false;
                GrdSummary.Cols[3].AllowEditing = false;
                GrdSummary.Cols[4].AllowEditing = false;
                GrdSummary.Cols[5].AllowEditing = false;
                GrdSummary.Cols[6].AllowEditing = false;
                GrdSummary.Cols[7].AllowEditing = false;
                GrdSummary.Cols[8].AllowEditing = false;
                GrdSummary.Cols[9].AllowEditing = false;
                GrdSummary.Cols[10].AllowEditing = false;
                GrdSummary.Cols[11].AllowEditing = false;
                GrdSummary.Cols[12].AllowEditing = false;
                GrdSummary.Cols[13].AllowEditing = false;
                GrdSummary.Cols[14].AllowEditing = false;
                GrdSummary.Cols[15].AllowEditing = false;
                GrdSummary.Cols[16].AllowEditing = true;
                GrdSummary.Cols[17].AllowEditing = true;
                GrdSummary.Cols[18].AllowEditing = true;
                GrdSummary.Cols[19].AllowEditing = false;
                GrdSummary.Cols[20].AllowEditing = false;


        


                GrdSummary.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdSummary.AllowDragging = AllowDraggingEnum.Both;
                GrdSummary.AllowFreezing = AllowFreezingEnum.Both;
                GrdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                C1.Win.C1FlexGrid.CellStyle cc1 = this.GrdSummary.Styles.Add("ColumnColor1");
                cc1.BackColor = Color.Red;
                cc1.Font = new Font("Arial", 10, FontStyle.Bold);


                SW.SWRowHeaderNoComp(GrdSummary);
                GrdSummary.AutoSizeCols();
                //Cursor.Current = Cursors.Default;
                GrdSummary.Rows.Add();
                int c1 = GrdSummary.Rows.Count;
                GrdSummary[c1 - 1, 0] = "Total";
                GrdSummary[c1 - 1, 5] = Convert.ToDouble(a).ToString("F2");
                GrdSummary[c1 - 1, 6] = Convert.ToDouble(a1).ToString("F2");
                GrdSummary[c1 - 1, 7] = Convert.ToDouble(a2).ToString("F2");
                GrdSummary[c1 - 1, 8] = Convert.ToDouble(a11).ToString("F2");
                GrdSummary[c1 - 1, 9] = Convert.ToDouble(a12).ToString("F2");
                GrdSummary[c1 - 1, 10] = Convert.ToDouble(a3).ToString("F2");
                GrdSummary[c1 - 1, 11] = Convert.ToDouble(a4).ToString("F2");
                GrdSummary[c1 - 1, 12] = Convert.ToDouble(a7).ToString("F2");
                GrdSummary[c1 - 1, 13] = Convert.ToDouble(a5).ToString("F2");
                GrdSummary[c1 - 1, 14] = Convert.ToDouble(a6).ToString("F2");
                GrdSummary[c1 - 1, 15] = Convert.ToDouble(a15).ToString("F2");
                GrdSummary[c1 - 1, 16] = Convert.ToDouble(a8).ToString("F2");
                GrdSummary[c1 - 1, 17] = Convert.ToDouble(a14).ToString("F2");
                GrdSummary[c1 - 1, 18] = Convert.ToDouble(a13).ToString("F2");
                GrdSummary[c1 - 1, 19] = Convert.ToDouble(a9).ToString("F2");
                GrdSummary[c1 - 1, 20] = Convert.ToDouble(a10).ToString("F2");
        }
        //private void ClosingQty()
        //{
        //    Double OpenQty = 0.00, StockInwardQty = 0.00, DespatchQty = 0.00, ClosingQty = 0.00, ClosingQty1 = 0.00 , _TotDespatch = 0.00, _TotClosing = 0.00, _TotCurrAvl = 0.00;
        //    for (int i = 0; i < GrdSummary.Rows.Count - 2; i++)
        //    {
        //        check();
        //        ClosingQty = Convert.ToDouble(GrdSummary[i + 2, 10]);
        //        OpenQty = Convert.ToDouble(GrdSummary[i + 2, 11]);
        //        StockInwardQty = Convert.ToDouble(GrdSummary[i + 2, 12]);
        //        DespatchQty = Convert.ToDouble(GrdSummary[i + 2, 13]);
        //        ClosingQty1 = Convert.ToDouble((OpenQty + StockInwardQty) - DespatchQty);
        //        GrdSummary[i + 2, 14] = Convert.ToDouble(ClosingQty1);
        //        GrdSummary[i + 2, 15] = Convert.ToDouble(ClosingQty + ClosingQty1);
        //        _TotDespatch = _TotDespatch + ClosingQty1;
        //        _TotClosing = _TotClosing + Convert.ToDouble(GrdSummary[i + 2, 14]);
        //        _TotCurrAvl = _TotCurrAvl + Convert.ToDouble(GrdSummary[i + 2, 15]);
         
        //    }
        //   // GrdSummary.Rows.Add();
        //    int c1 = GrdSummary.Rows.Count;
        //    GrdSummary[c1 - 1, 0] = "Total";
        //    GrdSummary[c1 - 1, 13] = Convert.ToDouble(_TotDespatch).ToString("F2");
        //    GrdSummary[c1 - 1, 14] = Convert.ToDouble(_TotClosing).ToString("F2");
        //    GrdSummary[c1 - 1, 15] = Convert.ToDouble(_TotCurrAvl).ToString("F2");

        //}
        private void ClosingQty()
        {
            double OpenQty = 0.00, StockInwardQty = 0.00,ShortageQty=0.00, DespatchQty = 0.00, ClosingQty = 0.00, ClosingQty1 = 0.00,InproInsp=0.00,RejQty =0.00;
            double _ToShortageQty =0.00, _TotDespatch = 0.00, _TotClosing = 0.00, _TotCurrAvl = 0.00,  _ToRejQty = 0.00,_ToInproInsp = 0.00;

            int rowCount = GrdSummary.Rows.Count;

            // Ensure there are enough rows to process
            if (rowCount < 3) return;

            for (int i = 2; i < rowCount - 1; i++) // Start from row index 2
            {
                check(); // Ensure this method doesn't modify the row structure

                // Safely convert values, handling empty or non-numeric cells
                ClosingQty = SafeConvert(GrdSummary[i, 12]);
                OpenQty = SafeConvert(GrdSummary[i, 13]);
                StockInwardQty = SafeConvert(GrdSummary[i, 14]);
                ShortageQty = SafeConvert(GrdSummary[i, 15]);
                DespatchQty = SafeConvert(GrdSummary[i, 16]);
                InproInsp = SafeConvert(GrdSummary[i, 17]);
                RejQty = SafeConvert(GrdSummary[i, 18]);
                ClosingQty1 = ((((OpenQty + StockInwardQty) - DespatchQty) -InproInsp)- RejQty);
                GrdSummary[i, 19] = ClosingQty1;
                GrdSummary[i, 20] = ClosingQty + ClosingQty1;

                // Accumulate totals
                _ToShortageQty += ShortageQty;
                _TotDespatch += DespatchQty;
                _ToInproInsp += InproInsp;
                _ToRejQty += RejQty;
                _TotClosing += ClosingQty1;
                _TotCurrAvl += Convert.ToDouble(GrdSummary[i, 20]);
            }

            // Update the last row with totals
            int lastRow = GrdSummary.Rows.Count - 1;
            if (lastRow >= 0)
            {
                GrdSummary[lastRow, 0] = "Total";
                GrdSummary[lastRow, 15] = _ToShortageQty.ToString("F2");
                GrdSummary[lastRow, 16] = _TotDespatch.ToString("F2");
                GrdSummary[lastRow, 17] = _ToInproInsp.ToString("F2");
                GrdSummary[lastRow, 18] = _ToRejQty.ToString("F2");
                GrdSummary[lastRow, 19] = _TotClosing.ToString("F2");
                GrdSummary[lastRow, 20] = _TotCurrAvl.ToString("F2");
            }
        }

        // Safe conversion method to prevent errors
        private double SafeConvert(object value)
        {
            if (value == null || value == DBNull.Value || string.IsNullOrWhiteSpace(value.ToString()))
                return 0.00;

            double result;
            if (double.TryParse(value.ToString(), out result))
                return result;

            return 0.00; // Return 0 if conversion fails
        }



        private void BtnProcess_Click(object sender, EventArgs e)
        {
           

            //if (TxtLocCode.Text == "")
            //{
            //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
            //    TxtLocCode.Focus();
            //    return;
            //}

            //if (TxtLocCode.Text != "" )
            //{

                if (ChkCumulative.Checked == false)
                {
                    Itemtrack();
                }
                else if (ChkCumulative.Checked == true)
                {
                    ItemtrackDate();
                    check();
                }
             
          //  }

    
           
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
                //if (TxtLocCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtLocCode.Focus();
                //}
                //else
                //{
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
                    FrmV.Show(this);

                //}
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
                //if (TxtLocCode.Text == "")
                //{
                //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                //    TxtLocCode.Focus();
                //}
                //else
                //{
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                //}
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
                    //if (TxtLocCode.Text == "")
                    //{
                    //    MessageBox.Show("Select The Location Code", SW.strCompanyName);
                    //    TxtLocCode.Focus();
                    //}

                    //else
                    //{
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
                        FrmV.Show(this);
                        e.Handled = true;
                    //}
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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

                    GrdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                    System.Diagnostics.Process.Start(sfd.FileName);
                   
                }
             
        }

        private void TxtMain_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("MainGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack1");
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
            ChkCat.Checked = false;
            ChkListMainGroup.SelectedIndex=0;
            CmbMainGroup();
            DtProcess.Rows.Clear();
            GridOverallTransactionItemwiseTracking.Rows = 1;
            GridOverallTransactionItemwiseTracking.FixedRows = 1;
            GridOverallTransactionItemwiseTracking.Cols = 1;
            progressBar1.Visible = false;
            if (TxtLocCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
            }
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkCat.Checked == true)
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, false);
                }
            }
        }
        private void CmbMainGroup()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectOverAllStock("", "", "", "", "MainGroup", DtAllocatetmp);
            if (dt.Rows.Count > 0)
            {
                ChkListMainGroup.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    ChkListMainGroup.Items.Add(dt.Rows[i]["MainGroupName"].ToString());
                }
                //ChkListCat.SelectedIndex = 0;
            }
        }

        private void ChkListMainGroup_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {

                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkDatewise_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkDatewise.Checked == true)
            {
                LblFrom.Visible = true;
                LblTo.Visible = true;
                TxtFrom.Visible = true;
                TxtTo.Visible = true;
            }
            else if (ChkDatewise.Checked == false)
            {
                LblFrom.Visible = false;
                LblTo.Visible = false;
                TxtFrom.Visible = false;
                TxtTo.Visible = false;
            }
        }

        private void GrdSummary_Click(object sender, EventArgs e)
        {
            ClosingQty();
        }

        private void GrdSummary_EnterCell(object sender, EventArgs e)
        {
            ClosingQty();
        }

        private void GrdSummary_LeaveCell(object sender, EventArgs e)
        {
            ClosingQty();
        }

        private void GrdSummary_Validated(object sender, EventArgs e)
        {
            ClosingQty();
        }

        //private void GrdSummary_LeaveCell(object sender, EventArgs e)
        //{
        //    if (TxtLocCode.Text != "")
        //    {

        //        if (ChkCumulative.Checked == false)
        //        {
        //            Itemtrack();
        //        }
        //        else if (ChkCumulative.Checked == true)
        //        {
        //            ItemtrackDate();
        //        }

        //    }

        //}





      
    }
}



            
      