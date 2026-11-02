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
    public partial class FrmToolHistroyCard : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataSet DS = new DataSet();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        DataTable DT = new DataTable();
        DataSet ds = new DataSet();
        public FrmToolHistroyCard()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmMachineHistroyCard_Load(object sender, EventArgs e)
        {
            // SW.SWFormColor(this);
           
            //SW.SetFunctionalrights("Tool Maintenance", "Tool History Card Report");
            //if (MdlAuto.ToolHistory == "Production") SW.SetFunctionalrights("Production", "Tool History Card Report");
            CmbType.SelectedIndex = -1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
            if (MdlAuto.ToolHistoryNewFormat == 1)
            {
                GrdPOFlx.Visible = true;
            }
            if (MdlAuto.ToolHistoryNewFormat == 2)
            {
                GrdCom.Visible = true;
            }
        }

        private void FrmMachineHistroyCard_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMachineHistroyCard_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Tool Maintenance", "Tool History Card Report");
                if (MdlAuto.ToolHistory == "Production") SW.SetFunctionalrights("Production", "Tool History Card Report");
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                    FrmV.Show(this);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            lblHelp.Visible = true;
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                     
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                        FrmV.Show(this);
                    
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            lblHelp.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
               
                    if (TxtLocationCode.Text != "")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
               
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label2.Visible = true;
        }

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                  
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                   
                        if (TxtLocationCode.Text != "")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                 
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
            label2.Visible = false;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {

                if (MdlAuto.ToolHistory == "Production")
                {
                    switch (_strOpt)
                    {
                        case "Location":

                            SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location ", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            break;

                        case "Item":

                            SW.SWComSearch("select distinct a.ToolCode,a.ToolName,b.ToolLife,C.CustomerPartNo from Tbl_PrdEntryTool a left join  Tbl_toolmaster b on a.ToolCode=b.ToolCode left join Tbl_ItemHd c on a.ItemCode=c.ItemCode", "Item", "a.ToolCode", "a.ToolName", this, "", "Tool Code", "Tool Name", "Asc", "b.ToolLife", "Tool Life", "C.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            break;
                        case "Part":

                            SW.SWComSearch("select distinct a.ItemCode,b.itemname from Tbl_PrdEntryTool a , Tbl_ItemHd b where a.ItemCode=b.itemcode and a.ToolCode='" + TxtToolCode.Text + "' ", "Part", "a.ItemCode", "b.itemname", this, "where", "Part Code", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                    }
                }
                else
                {
                    switch (_strOpt)
                    {
                        case "Location":

                            SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location ", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                            break;

                        case "Item":

                            SW.SWComSearch("select distinct a.ToolCode,a.ToolName,b.ToolLife,c.CustomerPartNo from Tbl_PrdEntryTool a left join  Tbl_toolmaster b on a.ToolCode=b.ToolCode left join Tbl_ItemHd c on a.ItemCode=c.ItemCode ", "Item", "a.ToolCode", "a.ToolName", this, "", "Tool Code", "Tool Name", "Asc", "b.ToolLife", "Tool Life", "C.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            break;
                        case "Part":

                            SW.SWComSearch("select distinct a.ItemCode,b.itemname from Tbl_PrdEntryTool a , Tbl_ItemHd b where a.ItemCode=b.itemcode and a.ToolCode='" + TxtToolCode.Text + "' ", "Part", "a.ItemCode", "b.itemname", this, "where", "Part Code", "Part Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;

                    }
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
                        GrdPOFlx.Rows = 1;
                        break;

                    case "Item":
                        TxtToolCode.Text = FrmView.listvar;
                        TxtToolName.Text = FrmView.ListSubVar;
                        TxtQty.Text = FrmView.ListSubVar1;
                        TxtCustomerPartNo.Text = FrmView.ListSubVar2;
                        //  GrdPOFlx.Rows = 1;
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text  = FrmView.ListSubVar;
                        //  GrdPOFlx.Rows = 1;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            if (TxtLocationCode.Text != "")
            {
                //SW.SetFunctionalrights("Tool Maintenance", "Tool History Card Report");
                //if (MdlAuto.ToolHistory == "Production") SW.SetFunctionalrights("Production", "Tool History Card Report");
                    LoadRpt();
 
              
            }
            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void BtnExcelExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPOFlx.SaveExcel(sfd.FileName, FileFlags.IncludeMergedRanges);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void _btnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPOFlx.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdPOFlx.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.FitToPage);
        }

        private void btnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtToolCode.Clear();
            TxtToolName.Clear();
            TxtPartNo.Clear();
            TxtPartName.Clear();
            CmbType.SelectedIndex = -1;
            GrdPOFlx.Rows = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }
        }
        public void LoadRpt()
        {
            try
            {
              
                if (MdlAuto.ToolHistoryNewFormat == 1)
                {

                    double prdqty = 0;
                    GrdPOFlx.Visible = true;
                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();


                  

                    GrdPOFlx.AllowMerging = AllowMergingEnum.FixedOnly;
                    //GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictRows;
                    //GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;


                    
                    GrdPOFlx.Rows = 0;
                    GrdPOFlx.Rows = 5;
                    GrdPOFlx.FixedRows = 5;
                    GrdPOFlx.Cols = 10;
                    //GrdPOFlx.FixedCols = 10;
                    dt = BL.SelectToolCard(TxtLocationCode.Text, TxtToolCode.Text, TxtPartNo.Text, "Tool");


                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdPOFlx.Cols - 1, TxtLocationName.Text);
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, 4, "TOOL HISTORY CARD");
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 6, 1, GrdPOFlx.Cols - 1, "TOOL LIFE:" + TxtQty.Text + "");
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, 4, "PART NUMBER :" + TxtCustomerPartNo.Text + "");
                    GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 6, 2, GrdPOFlx.Cols - 1, "TOOL NAME:" + TxtToolName.Text + "");

                  


                    GrdPOFlx[3, 0] = "SI NO";
                    GrdPOFlx[4, 0] = "SI NO";
                    GrdPOFlx[3, 1] = "Date";
                    GrdPOFlx[4, 1] = "Date";
                    GrdPOFlx[3, 2] = "Operation Name";
                    GrdPOFlx[4, 2] = "Operation Name";
                    GrdPOFlx[3, 3] = "Production Qty";
                    GrdPOFlx[4, 3] = "Production Qty";
              
                    GrdPOFlx[3, 4] = "Cum Qty";
                    GrdPOFlx[4, 4] = "Cum Qty";
                    GrdPOFlx[3, 5] = "LAST OFF";
                    GrdPOFlx[3, 6] = "LAST OFF";



                    GrdPOFlx[4, 5] = "OK";

                    GrdPOFlx[4, 6] = "NOT OK";
                    GrdPOFlx[3, 7] = "CAUSE ANALYSIS AND CORRECTIVE ACTION WITH DATE";
                    GrdPOFlx[4, 7] = "CAUSE ANALYSIS AND CORRECTIVE ACTION WITH DATE";

                    GrdPOFlx[3, 8] = "FINAL RESULT AFER CORRECTIVE WITH DATE";
                    GrdPOFlx[4, 8] = "FINAL RESULT AFER CORRECTIVE WITH DATE";

                    GrdPOFlx[3, 9] = "REMARKS";
                    GrdPOFlx[4, 9] = "REMARKS";


                    GrdPOFlx.set_MergeRow(0, true);
                    GrdPOFlx.set_MergeRow(1, true);
                    GrdPOFlx.set_MergeRow(2, true);
                    GrdPOFlx.set_MergeRow(3, true);
                    GrdPOFlx.set_MergeRow(4, true);




                    GrdPOFlx.set_MergeCol(0, true);
                    GrdPOFlx.set_MergeCol(1, true);
                    GrdPOFlx.set_MergeCol(2, true);
                    GrdPOFlx.set_MergeCol(3, true);

                    GrdPOFlx.set_MergeCol(4, true);
                    GrdPOFlx.set_MergeCol(5, true);
                    GrdPOFlx.set_MergeCol(6, true);


                    GrdPOFlx.set_MergeCol(7, true);

                    GrdPOFlx.set_MergeCol(8, true);

                    GrdPOFlx.set_MergeCol(9, true);

                    //GrdPOFlx.set_MergeCol(10, true);

                    //GrdPOFlx.set_MergeCol(11, true);


                    if (dt.Rows.Count > 0)
                    {

                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                            GrdPOFlx[GrdPOFlx.Rows - 1, 0] = dt.Rows[i]["SINO"].ToString();
                            GrdPOFlx[GrdPOFlx.Rows - 1, 1] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdPOFlx[GrdPOFlx.Rows- 1, 2] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", dt.Rows[i]["OpCode"].ToString());
                            GrdPOFlx[GrdPOFlx.Rows- 1, 3] = dt.Rows[i]["PrdQty"].ToString();
                            prdqty = prdqty + Convert.ToDouble(dt.Rows[i]["PrdQty"].ToString());
                            GrdPOFlx[GrdPOFlx.Rows - 1, 4] = Convert.ToDouble(prdqty);
                             //GrdPOFlx[GrdPOFlx.Rows - 1, 5]="";
                             GrdPOFlx[GrdPOFlx.Rows - 1, 5]="";
                             GrdPOFlx[GrdPOFlx.Rows - 1, 6]="";
                             GrdPOFlx[GrdPOFlx.Rows - 1, 7] = "";
                              GrdPOFlx[GrdPOFlx.Rows - 1, 8] = "";
                               GrdPOFlx[GrdPOFlx.Rows - 1, 9] = "";
                        }
                    }
                   // GrdPOFlx.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpBackColor, 0, 0, 4, GrdPOFlx.Cols - 1, Color.LightBlue);

                    //SW.SWRowHeaderNocomp(GrdPOFlx);
                   
                    GrdPOFlx.AutoSizeCols();


                }
                else if (MdlAuto.ToolHistoryNewFormat == 2)
                {
                    double prdqty = 0;

                    DataTable dt = new DataTable();
                    DataTable dtL1 = new DataTable();
                    DataTable dtL2 = new DataTable();
                    dt = BL.SelectToolCard(TxtLocationCode.Text, TxtToolCode.Text, TxtPartNo.Text, "Tool");

                    if (dt.Rows.Count > 0)
                    {


                        GrdCom.Rows.Count = 1;
                        GrdCom.Cols.Count = 5;

                        GrdCom[0, 0] = "SI NO";
                        GrdCom[0, 1] = "Date";
                        GrdCom[0, 2] = "Operation Name";
                        GrdCom[0, 3] = "Production Qty";
                        GrdCom[0, 4] = "Cum Qty";

                        GrdCom.Cols[0].Width = 50;
                        GrdCom.Cols[1].Width = 150;
                        GrdCom.Cols[2].Width = 250;
                        GrdCom.Cols[3].Width = 200;
                        GrdCom.Cols[4].Width = 150;

                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdCom.Rows.Add();
                            GrdCom[GrdCom.Rows.Count - 1, 0] = dt.Rows[i]["SINO"].ToString();
                            GrdCom[GrdCom.Rows.Count - 1, 1] = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdCom[GrdCom.Rows.Count - 1, 2] = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", dt.Rows[i]["OpCode"].ToString());
                            GrdCom[GrdCom.Rows.Count - 1, 3] = dt.Rows[i]["PrdQty"].ToString();
                            prdqty = prdqty + Convert.ToDouble(dt.Rows[i]["PrdQty"].ToString());
                            GrdCom[GrdCom.Rows.Count - 1, 4] = Convert.ToDouble(prdqty);

                        }
                    }
                    //SW.SWRowHeaderNocomp(GrdCom);


                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadMaintennance()
        {
            try
            {
                GrdPOFlx.Cols = 13;
                GrdPOFlx.Rows = 1;
                DataTable dt = new DataTable();
                DataTable dtL1 = new DataTable();
                DataTable dtL2 = new DataTable();
                dt = BL.SelectMachineCard(TxtLocationCode.Text, TxtToolCode.Text, MdlAuto.StrAccYear, "Maintennance");
                if (dt.Rows.Count > 0)
                {
                    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                    GrdPOFlx.Tree.Style = TreeStyleFlags.None;

                    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
                    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
                    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
                    GrdPOFlx[0, 0] = "SL No";
                    GrdPOFlx[0, 1] = "Machine Code";
                    GrdPOFlx[0, 2] = "Machine Name";
                    GrdPOFlx[0, 3] = " Maintenance Category Code";
                    GrdPOFlx[0, 4] = " Maintenance Category Name";
                    GrdPOFlx[0, 5] = "BreakDown Hours";
                    GrdPOFlx[0, 6] = "Service Hours";
                    GrdPOFlx[0, 7] = "Waiting for Spares(Hr)";
                    GrdPOFlx[0, 8] = "Waiting for Maintain(Hr)";
                    GrdPOFlx[0, 9] = "Spare Code";
                    GrdPOFlx[0, 10] = "Spare Name";
                    GrdPOFlx[0, 11] = "Spare Qty";
                    GrdPOFlx[0, 12] = "Rate";
                    GrdPOFlx.set_ColHidden(11, false);
                    GrdPOFlx.set_ColHidden(12, false);

                    int j = 0;

                    for (int i = 1; i <= dt.Rows.Count; i++)
                    {
                        GrdPOFlx.Rows = GrdPOFlx.Rows + 1;
                        GrdPOFlx[i, 1] = dt.Rows[j]["ItemCode"].ToString();
                        GrdPOFlx[i, 2] = SW.SWGet_Name("ItemName", "Tbl_MainTypeDt", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 3] = dt.Rows[j]["MainCode"].ToString();
                        GrdPOFlx[i, 4] = SW.SWGet_Name("MainName", "Tbl_MainType", "MainCode", dt.Rows[j]["MainCode"].ToString());
                        GrdPOFlx[i, 5] = dt.Rows[j]["TotalDownTime"].ToString();
                        GrdPOFlx[i, 6] = SW.SWGet_Name("ServiceHours", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 7] = SW.SWGet_Name("WaitingHrsForSpares", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 8] = SW.SWGet_Name("WaitingHrsForMaintain", "Tbl_MBDMaintainanceHd", "ItemCode", dt.Rows[j]["ItemCode"].ToString());
                        GrdPOFlx[i, 9] = dt.Rows[j]["SpareCode"].ToString();
                        GrdPOFlx[i, 10] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 11] = SW.SWGet_Name("Qty", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[j]["SpareCode"].ToString());
                        GrdPOFlx[i, 12] = SW.SWGet_Name("Rate", "Tbl_MBDMaintainanceDt", "SpareCode", dt.Rows[j]["SpareCode"].ToString());
                        j++;
                    }
                    GrdPOFlx.AutoSizeCols();
                    SW.SWRowHeaderNocomp(GrdPOFlx);



                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, this.Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtToolCode.Clear();
            TxtToolName.Clear();
            GrdPOFlx.Rows = 1;
            if (TxtLocationCode.Text == "")
            {
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            }


        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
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

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ToolCard");
                    FrmV.Show(this);

                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
    }
}
