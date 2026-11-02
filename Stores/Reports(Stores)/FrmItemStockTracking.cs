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
    public partial class FrmItemStockTracking : Form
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

        public FrmItemStockTracking()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmJobInitiationNote_Load(object sender, EventArgs e)
        {
            try
            {
                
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
                       
                         if (TxtLocCode.Text != "" && TxtMain.Text=="" && TxtSub.Text=="")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from ViwItemAllDetails  where ItemName<>'EMPTY'  ", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text != "" && TxtSub.Text == "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from ViwItemAllDetails where Locationcode='" + TxtLocCode.Text + "' and MainGroup='" + TxtMain.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else if (TxtLocCode.Text != "" && TxtMain.Text == "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from ViwItemAllDetails where Locationcode='" + TxtLocCode.Text + "' and SubGroup='" + TxtSub.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            } 
                            else if (TxtLocCode.Text != ""  && TxtMain.Text != "" && TxtSub.Text != "")
                            {
                                SW.SWComSearch("Select DISTINCT ItemCode,ItemName,CustomerPartNo from ViwItemAllDetails where Locationcode='" + TxtLocCode.Text + "' and MainGroup='" + TxtMain.Text + "' and SubGroup='" + TxtSub.Text + "'", "ItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                       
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
                        GridItemTrans.Rows = 1;
                        GridItemTrans.FixedRows = 1;
                        GridItemTrans.Cols = 1;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        DtProcess.Rows.Clear();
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
        private void Itemtrack()
        {
            progressBar1.Value = 1;
            progressBar1.Maximum = 100;
            progressBar1.Visible = true;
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
            DtProcess = BL.SelectOverAllItemStockTrack(TxtItemCode.Text, "", "", TxtLocCode.Text, "Process", DtAllocate);

            if (DtProcess.Rows.Count > 0)
            {

                GridItemTrans.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GridItemTrans.Rows = 3;
                GridItemTrans.FixedRows = 3;
                GridItemTrans.Cols = 19;

                ///  GridItemTrans.WordWrap = true;
                ///    GridItemTrans.set_ColWidth(2,125);

                GridItemTrans.set_MergeRow(0, true);

                for (int i = 4; i <= 11; i++)
                {
                    GridItemTrans[0, i] = "Stock Location";
                    GridItemTrans.set_MergeCol(i, true);
                }

                for (int i = 12; i <= 16; i++)
                {
                    GridItemTrans[0, i] = "Pending Location";
                    GridItemTrans.set_MergeCol(i, true);
                }

                for (int i = 17; i <= 18; i++)
                {
                    GridItemTrans[0, i] = "Total Qty";
                    GridItemTrans.set_MergeCol(i, true);
                }

                GridItemTrans[1, 1] = "Item Code";
                GridItemTrans[1, 3] = "Item Name";
                GridItemTrans[1, 2] = "Customer PartNo";

                GridItemTrans[1, 4] = "Main Stock";
                GridItemTrans[1, 5] = "Issue Stock";
                GridItemTrans[1, 6] = "Part Stock";
                GridItemTrans[1, 7] = "SC Stock";
                GridItemTrans[1, 8] = "Scrap Stock";
                GridItemTrans[1, 9] = "Rework Stock";
                GridItemTrans[1, 10] = "ReturnToParty Stock";
                GridItemTrans[1, 11] = "Customer Stock";

                GridItemTrans[1, 12] = "Supplier Insp Pending";
                GridItemTrans[1, 13] = "Inward Pending";
                GridItemTrans[1, 14] = "LineReturn Insp Pending";
                GridItemTrans[1, 15] = "Subcontractor Pending";
                GridItemTrans[1, 16] = "Returnable Dc Pending";

                GridItemTrans[1, 17] = "Stock Location Total";
                GridItemTrans[1, 18] = "Pending Location Total";



                progressBar1.Maximum = DtProcess.Rows.Count;


                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {


                    GridItemTrans.Rows += 1;
                    GridItemTrans[GridItemTrans.Rows - 1, 1] = DtProcess.Rows[i]["Itemcode"];
                    GridItemTrans[GridItemTrans.Rows - 1, 3] = DtProcess.Rows[i]["ItemName"];
                    GridItemTrans[GridItemTrans.Rows - 1, 2] = DtProcess.Rows[i]["CustomerPartNo"];


                    GridItemTrans[GridItemTrans.Rows - 1, 4] = DtProcess.Rows[i]["MainStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 5] = DtProcess.Rows[i]["IssStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 6] = DtProcess.Rows[i]["PartStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 7] = DtProcess.Rows[i]["ScStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 8] = DtProcess.Rows[i]["ScrapStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 9] = DtProcess.Rows[i]["RWStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 10] = DtProcess.Rows[i]["PartyStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 11] = DtProcess.Rows[i]["CustomerStock"];

                    GridItemTrans[GridItemTrans.Rows - 1, 12] = DtProcess.Rows[i]["SupinsPnd"];
                    GridItemTrans[GridItemTrans.Rows - 1, 13] = DtProcess.Rows[i]["MainStPnd"];
                    GridItemTrans[GridItemTrans.Rows - 1, 14] = DtProcess.Rows[i]["LineRetInsPnd"];
                    GridItemTrans[GridItemTrans.Rows - 1, 15] = DtProcess.Rows[i]["SCPnd"];
                    GridItemTrans[GridItemTrans.Rows - 1, 16] = DtProcess.Rows[i]["RetGrnPnd"];

                    double stkqty = Convert.ToDouble(DtProcess.Rows[i]["MainStk"]) + Convert.ToDouble(DtProcess.Rows[i]["IssStk"]) + Convert.ToDouble(DtProcess.Rows[i]["PartStk"]) + Convert.ToDouble(DtProcess.Rows[i]["ScStk"]) + Convert.ToDouble(DtProcess.Rows[i]["ScrapStk"]) + Convert.ToDouble(DtProcess.Rows[i]["PartyStk"]) + Convert.ToDouble(DtProcess.Rows[i]["RWStk"]) + Convert.ToDouble(DtProcess.Rows[i]["CustomerStock"]);
                    double PndQty = Convert.ToDouble(DtProcess.Rows[i]["SupinsPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["MainStPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["LineRetInsPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["SCPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["RetGrnPnd"]);
                    GridItemTrans[GridItemTrans.Rows - 1, 17] = Convert.ToDouble(stkqty);
                    GridItemTrans[GridItemTrans.Rows - 1, 18] = Convert.ToDouble(PndQty);
                    progressBar1.Value = i;
                    Num();
                }
                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GridItemTrans.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, GridItemTrans.Cols - 1, true);
                //GridItemTrans.set_RowHeight(1, 36);
                //GridItemTrans.set_RowHeight(0, 36);
            }
            else
            {
                MessageBox.Show("Data Does Not Exists", SW.strCompanyName);
            }

            GridItemTrans.AllowFreezing = AllowFreezingEnum.Both;
            GridItemTrans.AutoSizeRows();
            GridItemTrans.AutoSizeCols();
            GridItemTrans.AllowEditing = false;

            this.Cursor = Cursors.Default;
            SW.SWRowHeaderNocomp(GridItemTrans);
            progressBar1.Visible = false;
        }


        private void ItemtrackDate()
        {
            progressBar1.Value = 1;
            progressBar1.Maximum = 100;
            progressBar1.Visible = true;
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
            DtProcess = BL.SelectOverAllItemStockTrackDate(TxtItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtLocCode.Text, "Process", DtAllocate);

            if (DtProcess.Rows.Count > 0)
            {

                GridItemTrans.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GridItemTrans.Rows = 3;
                GridItemTrans.FixedRows = 3;
                GridItemTrans.Cols = 19;

                ///  GridItemTrans.WordWrap = true;
                ///    GridItemTrans.set_ColWidth(2,125);

                GridItemTrans.set_MergeRow(0, true);

                for (int i = 4; i <= 11; i++)
                {
                    GridItemTrans[0, i] = "Stock Location";
                    GridItemTrans.set_MergeCol(i, true);
                }

                for (int i = 12; i <= 16; i++)
                {
                    GridItemTrans[0, i] = "Pending Location";
                    GridItemTrans.set_MergeCol(i, true);
                }

                for (int i = 17; i <= 18; i++)
                {
                    GridItemTrans[0, i] = "Total Qty";
                    GridItemTrans.set_MergeCol(i, true);
                }

                GridItemTrans[1, 1] = "Item Code";
                GridItemTrans[1, 3] = "Item Name";
                GridItemTrans[1, 2] = "Customer PartNo";

                GridItemTrans[1, 4] = "Main Stock";
                GridItemTrans[1, 5] = "Issue Stock";
                GridItemTrans[1, 6] = "Part Stock";
                GridItemTrans[1, 7] = "SC Stock";
                GridItemTrans[1, 8] = "Scrap Stock";
                GridItemTrans[1, 9] = "Rework Stock";
                GridItemTrans[1, 10] = "ReturnToParty Stock";
                GridItemTrans[1, 11] = "Customer Stock";

                GridItemTrans[1, 12] = "Supplier Insp Pending";
                GridItemTrans[1, 13] = "Inward Pending";
                GridItemTrans[1, 14] = "LineReturn Insp Pending";
                GridItemTrans[1, 15] = "Subcontractor Pending";
                GridItemTrans[1, 16] = "Returnable Dc Pending";

                GridItemTrans[1, 17] = "Stock Location Total";
                GridItemTrans[1, 18] = "Pending Location Total";



                progressBar1.Maximum = DtProcess.Rows.Count;


                for (int i = 0; i < DtProcess.Rows.Count; i++)
                {


                    GridItemTrans.Rows += 1;
                    GridItemTrans[GridItemTrans.Rows - 1, 1] = DtProcess.Rows[i]["Itemcode"];
                    GridItemTrans[GridItemTrans.Rows - 1, 3] = DtProcess.Rows[i]["ItemName"];
                    GridItemTrans[GridItemTrans.Rows - 1, 2] = DtProcess.Rows[i]["CustomerPartNo"];
   
	
                    GridItemTrans[GridItemTrans.Rows - 1, 4] = DtProcess.Rows[i]["MainStock"];
                    GridItemTrans[GridItemTrans.Rows - 1, 5] = DtProcess.Rows[i]["IsssueStock"];
                    GridItemTrans[GridItemTrans.Rows - 1, 6] = DtProcess.Rows[i]["PartStock"];
                    GridItemTrans[GridItemTrans.Rows - 1, 7] = DtProcess.Rows[i]["ScStock"];
                    GridItemTrans[GridItemTrans.Rows - 1, 8] = DtProcess.Rows[i]["ScrapStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 9] = DtProcess.Rows[i]["ReworkStk"];
                    GridItemTrans[GridItemTrans.Rows - 1, 10] = DtProcess.Rows[i]["RetToParty"];
                    GridItemTrans[GridItemTrans.Rows - 1, 11] = DtProcess.Rows[i]["CustomerStk"];

                    GridItemTrans[GridItemTrans.Rows - 1, 12] = DtProcess.Rows[i]["SupInsppnd"];
                    GridItemTrans[GridItemTrans.Rows - 1, 13] = DtProcess.Rows[i]["InwardPend"];
                    GridItemTrans[GridItemTrans.Rows - 1, 14] = DtProcess.Rows[i]["LineReturnPnd"];
                    GridItemTrans[GridItemTrans.Rows - 1, 15] = DtProcess.Rows[i]["SCinspPend"];
                    GridItemTrans[GridItemTrans.Rows - 1, 16] = DtProcess.Rows[i]["RetDcPend"];

                    double stkqty = Convert.ToDouble(DtProcess.Rows[i]["MainStock"]) + Convert.ToDouble(DtProcess.Rows[i]["IsssueStock"]) + Convert.ToDouble(DtProcess.Rows[i]["PartStock"]) + Convert.ToDouble(DtProcess.Rows[i]["ScStock"]) + Convert.ToDouble(DtProcess.Rows[i]["ScrapStk"]) + Convert.ToDouble(DtProcess.Rows[i]["ReworkStk"]) + Convert.ToDouble(DtProcess.Rows[i]["RetToParty"])+Convert.ToDouble(DtProcess.Rows[i]["CustomerStk"]);
                    double PndQty = Convert.ToDouble(DtProcess.Rows[i]["SupInsppnd"]) + Convert.ToDouble(DtProcess.Rows[i]["InwardPend"]) + Convert.ToDouble(DtProcess.Rows[i]["LineReturnPnd"]) + Convert.ToDouble(DtProcess.Rows[i]["SCinspPend"]) + Convert.ToDouble(DtProcess.Rows[i]["RetDcPend"]);
                    GridItemTrans[GridItemTrans.Rows - 1, 17] = Convert.ToDouble(stkqty);
                    GridItemTrans[GridItemTrans.Rows - 1, 18] = Convert.ToDouble(PndQty);
                    progressBar1.Value = i;
                    Num();
                }
                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 1, GridItemTrans.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GridItemTrans.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 1, GridItemTrans.Cols - 1, true);
                //GridItemTrans.set_RowHeight(1, 36);
                //GridItemTrans.set_RowHeight(0, 36);

                GridItemTrans.AllowFreezing = AllowFreezingEnum.Both;

                GridItemTrans.AutoSizeRows();
                GridItemTrans.AutoSizeCols();
                GridItemTrans.AllowEditing = false;

                this.Cursor = Cursors.Default;
                SW.SWRowHeaderNocomp(GridItemTrans);
                progressBar1.Visible = false;

            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
           

            if (TxtLocCode.Text == "")
            {
                MessageBox.Show("Select The Location Code", SW.strCompanyName);
                TxtLocCode.Focus();
                return;
            }

            if (TxtLocCode.Text != "" )
            {

                if (ChkDatewise.Checked == false)
                {
                    Itemtrack();
                }
                else if (ChkDatewise.Checked == true)
                {
                    ItemtrackDate();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OverAllItemStockTrack");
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
            GridItemTrans.Rows = 1;
            GridItemTrans.FixedRows = 1;
            GridItemTrans.Cols = 1;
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
     
     
    }
}



            
      