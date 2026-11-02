using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;
namespace SWOT_MFG
{
    public partial class FrmProductionSummaryRpt : Form
    {
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult, TmpInc;
        int IntIncNo;
        Blayer BL = new Blayer();
        DataTable Dt = new DataTable();
        DataTable DtDatas = new DataTable();
        DataRow DRows = null;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocatetmp = new DataTable();

        DataRow DRow5 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataRow DRow5Click = null;
        DataTable DtData5Click = new DataTable();
        DataTable DtAllocate5Click = new DataTable();

        public FrmProductionSummaryRpt()
        {
            InitializeComponent();
        }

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

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdProdSummary.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Operation":
                        TxtOpCode.Text = FrmView.listvar;
                        TxtOpName.Text = FrmView.ListSubVar;
                        break;
                    case "Category":
                        TxtCatCode.Text = FrmView.listvar;
                        TxtCatName.Text = FrmView.ListSubVar;
                        break;
                    case "PartCode":
                        TxtPartCode.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        break;
                    case "Material":
                        TxtMatCode.Text = FrmView.listvar;
                        TxtMatName.Text = FrmView.ListSubVar;
                        break;
                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        break;
                    case "SubGroup":
                        TxtSubGroupCode.Text = FrmView.listvar;
                        TxtSubGroupName.Text = FrmView.ListSubVar;
                        break;
                    case "Mould":
                        TxtMouldCode.Text = FrmView.listvar;
                        TxtMouldName.Text = FrmView.ListSubVar;
                        break;
                    case "Machine":
                        TxtMachineCode.Text = FrmView.listvar;
                        TxtMachineName.Text = FrmView.ListSubVar;
                        break;
                    case "RetItemCode":
                        TxtRetItemCode.Text = FrmView.listvar;
                        TxtRetItemName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtOpCode.Clear();
            TxtOpName.Clear();
            TxtCatCode.Clear();
            TxtCatName.Clear();
            TxtMatCode.Clear();
            TxtMatName.Clear();
            TxtPartCode.Clear();
            TxtPartName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtSubGroupCode.Clear();
            TxtSubGroupName.Clear();
            TxtMouldCode.Clear();
            TxtMouldName.Clear();
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            TxtRetItemCode.Clear();
            TxtRetItemName.Clear();
            CmbProdSummary.SelectedIndex = -1;
            GrdProdSummary.Rows.Count = 1;
            GrdInner.Visible = false;
            DtData5.Rows.Clear();
            DtAllocate5.Rows.Clear();
            DtData5Click.Rows.Clear();
            DtAllocate5Click.Rows.Clear();
        }
        public void LoadReport()
        {
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "Operation")
                {
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 5;
                    GrdProdSummary[0, 1] = "Operation Code";
                    GrdProdSummary[0, 2] = "Operation Name";
                    GrdProdSummary[0, 3] = "UserId";
                    GrdProdSummary[0, 4] = "Entry Date";
                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt(TxtOpCode.Text, "", "", "", "", "", "", "", "", "", "", CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["OperationCode"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["OperationName"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdProdSummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "FlowProcess")
                {
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 15;
                    GrdProdSummary[0, 1] = "Item Code";
                    GrdProdSummary[0, 2] = "Item Name";
                    GrdProdSummary[0, 3] = "UserId";
                    GrdProdSummary[0, 4] = "EntryDate";
                    GrdProdSummary[0, 5] = "Modiified By";
                    GrdProdSummary[0, 6] = "Operation Code";
                    GrdProdSummary[0, 7] = "Operation Name";
                    GrdProdSummary[0, 8] = "Operation Category";
                    GrdProdSummary[0, 9] = "Status";
                    GrdProdSummary[0, 10] = "Ret Item Code";
                    GrdProdSummary[0, 11] = "Ret Item Name";
                    GrdProdSummary[0, 12] = "Location";
                    GrdProdSummary[0, 13] = "Wiprate";
                    GrdProdSummary[0, 14] = "CustomerPartNo";
                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt("", TxtRetItemCode.Text, "", "", TxtItemCode.Text, "", TxtOpCode.Text, "", "", "", "", CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdProdSummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdProdSummary[i + 1, 5] = DtDatas.Rows[i]["ModiifiedBy"].ToString();
                            GrdProdSummary[i + 1, 6] = DtDatas.Rows[i]["OpCode"].ToString();
                            GrdProdSummary[i + 1, 7] = DtDatas.Rows[i]["OPerationName"].ToString();
                            GrdProdSummary[i + 1, 8] = DtDatas.Rows[i]["OpCategory"].ToString();
                            GrdProdSummary[i + 1, 9] = DtDatas.Rows[i]["Status"].ToString();
                            GrdProdSummary[i + 1, 10] = DtDatas.Rows[i]["RetItemCode"].ToString();
                            GrdProdSummary[i + 1, 11] = DtDatas.Rows[i]["RetItemName"].ToString();
                            GrdProdSummary[i + 1, 12] = DtDatas.Rows[i]["Location"].ToString();
                            GrdProdSummary[i + 1, 13] = DtDatas.Rows[i]["Wiprate"].ToString();
                            GrdProdSummary[i + 1, 14] = DtDatas.Rows[i]["CustomerPartNo"].ToString();


                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "Machine Category")
                {
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 5;
                    GrdProdSummary[0, 1] = "Category Code";
                    GrdProdSummary[0, 2] = "Category Name";
                    GrdProdSummary[0, 3] = "UserId";
                    GrdProdSummary[0, 4] = "Entry Date";
                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt("", "", "", "", "", "", "", "", TxtCatCode.Text, "", "", CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["CategoryCode"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["CategoryName"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdProdSummary[i + 1, 4] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "Sticker Configuration")
                {
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 9;
                    GrdProdSummary[0, 1] = "Sub Group Code";
                    GrdProdSummary[0, 2] = "Item Code";
                    GrdProdSummary[0, 3] = "Item Name";
                    GrdProdSummary[0, 4] = "PPC";
                    GrdProdSummary[0, 5] = "Burners";
                    GrdProdSummary[0, 6] = "Contents";
                    GrdProdSummary[0, 7] = "Item Status";
                    GrdProdSummary[0, 8] = "Status Date";
                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt("", "", "", "",TxtItemCode.Text, "", "", "", "", TxtSubGroupCode.Text, "", CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["SubGroup"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["ItemCode"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdProdSummary[i + 1, 4] = DtDatas.Rows[i]["PPC"].ToString();
                            GrdProdSummary[i + 1, 5] = DtDatas.Rows[i]["Burners"].ToString();
                            GrdProdSummary[i + 1, 6] = DtDatas.Rows[i]["Contents"].ToString();
                            GrdProdSummary[i + 1, 7] = DtDatas.Rows[i]["ItemStatus"].ToString();
                            GrdProdSummary[i + 1, 8] = DtDatas.Rows[i]["StatusDate"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "Mould Details")
                {
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 10;
                    GrdProdSummary[0, 1] = "Mould No";
                    GrdProdSummary[0, 2] = "Mould Name";
                    GrdProdSummary[0, 3] = "Product Code";
                    GrdProdSummary[0, 4] = "Product Name";
                    GrdProdSummary[0, 5] = "Mould Owned By";
                    GrdProdSummary[0, 6] = "Mould Type";
                    GrdProdSummary[0, 7] = "Cavity Type";
                    GrdProdSummary[0, 8] = "No Cavity";
                    GrdProdSummary[0, 9] = "Blocked Cavity";
                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt("", "", "", "",TxtItemCode.Text, "", "", "","", "", TxtMouldCode.Text, CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["MouldNo"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["MouldName"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["ProductCode"].ToString();
                            GrdProdSummary[i + 1, 4] = DtDatas.Rows[i]["ProductName"].ToString();
                            GrdProdSummary[i + 1, 5] = DtDatas.Rows[i]["MouldOwnedBy"].ToString();
                            GrdProdSummary[i + 1, 6] = DtDatas.Rows[i]["MouldType"].ToString();
                            GrdProdSummary[i + 1, 7] = DtDatas.Rows[i]["CavityType"].ToString();
                            GrdProdSummary[i + 1, 8] = DtDatas.Rows[i]["NoCavity"].ToString();
                            GrdProdSummary[i + 1, 9] = DtDatas.Rows[i]["BlockedCavity"].ToString();
                       
                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "Machine Details")
                {
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 11;
                    GrdProdSummary[0, 1] = "Category Code";
                    GrdProdSummary[0, 2] = "Category Name";
                    GrdProdSummary[0, 3] = "Machine Code";
                    GrdProdSummary[0, 4] = "Machine Name";
                    GrdProdSummary[0, 5] = "Operation Code";
                    GrdProdSummary[0, 6] = "Capacity";
                    GrdProdSummary[0, 7] = "Make";
                    GrdProdSummary[0, 8] = "Model";
                    GrdProdSummary[0, 9] = "Manufactured Date";
                    GrdProdSummary[0, 10] = "Productive";
                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt("","",TxtCatCode.Text, "", "","",TxtOpCode.Text, TxtMachineCode.Text, "", "", "", CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["CategoryCode"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["CategoryName"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["MachineCode"].ToString();
                            GrdProdSummary[i + 1, 4] = DtDatas.Rows[i]["MachineName"].ToString();
                            GrdProdSummary[i + 1, 5] = DtDatas.Rows[i]["Operation"].ToString();
                            GrdProdSummary[i + 1, 6] = DtDatas.Rows[i]["Capacity"].ToString();
                            GrdProdSummary[i + 1, 7] = DtDatas.Rows[i]["Make"].ToString();
                            GrdProdSummary[i + 1, 8] = DtDatas.Rows[i]["Model"].ToString();
                            GrdProdSummary[i + 1, 9] = Convert.ToDateTime(DtDatas.Rows[i]["ManufacturedDate"]).ToString("dd/MM/yyy");
                            GrdProdSummary[i + 1, 10] = DtDatas.Rows[i]["Productive"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {
                if (CmbProdSummary.Text == "BOM")
                {
                    
                    GrdProdSummary.Rows.Count = 1;
                    GrdProdSummary.Cols.Count = 18;
                    GrdProdSummary[0, 1] = "Part Code";
                    GrdProdSummary[0, 2] = "Part Name";
                    GrdProdSummary[0, 3] = "Category Code";
                    GrdProdSummary[0, 4] = "Category Name";
                    GrdProdSummary[0, 5] = "Material Code";
                    GrdProdSummary[0, 6] = "Material Name";
                    GrdProdSummary[0, 7] = "UserId";
                    GrdProdSummary[0, 8] = "EntryDate";
                    GrdProdSummary[0, 9] = "Standard";
                    GrdProdSummary[0, 10] = "Grade";
                    GrdProdSummary[0, 11] = "Quantity";
                    GrdProdSummary[0, 12] = "Length";
                    GrdProdSummary[0, 13] = "Width";
                    GrdProdSummary[0, 14] = "BOM No";
                    GrdProdSummary[0, 15] = "UOM";
                    GrdProdSummary[0, 16] = "Customer Part No";
                    GrdProdSummary[0, 17] = "Drawing No";
                    //GrdProdSummary[0, 16] = "Reference";

                    GrdProdSummary.Cols[1].Visible = true;
                    GrdProdSummary.Cols[2].Visible = true;
                    GrdProdSummary.Cols[3].Visible = true;
                    GrdProdSummary.Cols[4].Visible = true;
                    GrdProdSummary.Cols[5].Visible = true;
                    GrdProdSummary.Cols[6].Visible = true;
                    GrdProdSummary.Cols[7].Visible = true;
                    GrdProdSummary.Cols[8].Visible = true;
                    GrdProdSummary.Cols[9].Visible = true;
                    GrdProdSummary.Cols[10].Visible = true;
                    GrdProdSummary.Cols[11].Visible = true;
                    GrdProdSummary.Cols[12].Visible = true;
                    GrdProdSummary.Cols[13].Visible = true;
                    GrdProdSummary.Cols[14].Visible = true;
                    GrdProdSummary.Cols[15].Visible = true;
                    GrdProdSummary.Cols[16].Visible = true;
                    GrdProdSummary.Cols[17].Visible = true;
                    //GrdProdSummary.Cols[18].Visible = true;
                    for (int i = 0; i < GrdInner.Rows.Count; i++)
                    {
                        GrdInner.Rows[i][2] = 0;
                    }

                    CellStyle cs = GrdProdSummary.Styles.Add("First");
                    cs.Font = new Font(GrdProdSummary.Font, FontStyle.Bold);
                    GrdProdSummary.Rows[0].Style = cs;
                    GrdProdSummary.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
                    DtDatas = BL.SelectProductionSummaryRpt("", TxtPartCode.Text, TxtCatCode.Text, TxtMatCode.Text, "", "","", "", "", "", "", CmbProdSummary.Text);
                    if (DtDatas.Rows.Count > 0)
                    {
                        for (int i = 0; i < DtDatas.Rows.Count; i++)
                        {
                           
                            GrdProdSummary.Rows.Add();
                            GrdProdSummary[i + 1, 1] = DtDatas.Rows[i]["PartCode"].ToString();
                            GrdProdSummary[i + 1, 2] = DtDatas.Rows[i]["ItemName"].ToString();
                            GrdProdSummary[i + 1, 3] = DtDatas.Rows[i]["CategoryCode"].ToString();
                            GrdProdSummary[i + 1, 4] = DtDatas.Rows[i]["CategoryName"].ToString();
                            GrdProdSummary[i + 1, 5] = DtDatas.Rows[i]["MaterialCode"].ToString();
                            GrdProdSummary[i + 1, 6] = DtDatas.Rows[i]["MaterialName"].ToString();
                            GrdProdSummary[i + 1, 7] = DtDatas.Rows[i]["UserId"].ToString();
                            GrdProdSummary[i + 1, 8] = Convert.ToDateTime(DtDatas.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                            GrdProdSummary[i + 1, 9] = DtDatas.Rows[i]["Standard"].ToString();
                            GrdProdSummary[i + 1, 10] = DtDatas.Rows[i]["Grade"].ToString();
                            GrdProdSummary[i + 1, 11] = DtDatas.Rows[i]["Quantity"].ToString();
                            GrdProdSummary[i + 1, 12] = DtDatas.Rows[i]["Length"].ToString();
                            GrdProdSummary[i + 1, 13] = DtDatas.Rows[i]["Width"].ToString();
                            GrdProdSummary[i + 1, 14] = DtDatas.Rows[i]["BOMNo"].ToString();
                            GrdProdSummary[i + 1, 15] = DtDatas.Rows[i]["UOM"].ToString();
                            GrdProdSummary[i + 1, 16] = DtDatas.Rows[i]["CustomerPartNo"].ToString();
                            GrdProdSummary[i + 1, 17] = DtDatas.Rows[i]["DrawingNo"].ToString();

                            //GrdProdSummary[i + 1, 16] = DtDatas.Rows[i]["Reference"].ToString();
                        }
                        SW.SWRowHeaderNocomp(GrdProdSummary);
                        GrdProdSummary.AutoSizeCols();
                    }
                }
            }
        }

        public void LoadReport1()
        {
            if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
            {

                if (CmbProdSummary.Text == "BOM")
                {
                    GrdInner.Rows.Count = GrdProdSummary.Cols.Count;
                    GrdInner.Cols.Count = 3;
                    GrdInner[1, 1] = "Part Code";
                    GrdInner[2, 1] = "Part Name";
                    GrdInner[3, 1] = "Category Code";
                    GrdInner[4, 1] = "Category Name";
                    GrdInner[5, 1] = "Material Code";
                    GrdInner[6, 1] = "Material Name";
                    GrdInner[7, 1] = "UserId";
                    GrdInner[8, 1] = "EntryDate";
                    GrdInner[9, 1] = "Standard";
                    GrdInner[10, 1] = "Grade";
                    GrdInner[11, 1] = "Quantity";
                    GrdInner[12, 1] = "Length";
                    GrdInner[13, 1] = "Width";
                    GrdInner[14, 1] = "BOM No";
                    GrdInner[15, 1] = "UOM";
                    GrdInner[16, 1] = "Reference";
                    GrdInner[0, 2] = "Click";
                    GrdInner[0, 1] = "Columns";
                    //GrdInner.AutoSizeCols();
                    SW.SWRowHeaderNocomp(GrdInner);
                }
               
            }
        }


        private void BtnProcess_Click(object sender, EventArgs e)
        {
            GrdInner.Visible = false;
            if (CmbProdSummary.Text != "")
            {
               LoadReport();
                
            }
            else
            {
                MessageBox.Show("Please Select Type", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void TxtOpCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtOpCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Operation");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtOpCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtOpCode_Leave(object sender, EventArgs e)
        {
            label3.Visible = false;
        }

        private void TxtOpCode_Enter(object sender, EventArgs e)
        {
            label3.Visible = true;

        }
        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Operation":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {
                            if (CmbProdSummary.Text == "Operation")
                            {
                                string str = "select distinct OperationCode,OperationName from Tbl_Operation where 1=1 ";
                                SW.SWComSearch(str, "Operation", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbProdSummary.Text == "FlowProcess")
                            {
                                string str = "select distinct A.OpCode,b.OPerationName from Tbl_FlowProcessDt A,tbl_operation B where a.OpCode=b.OperationCode ";
                                if (TxtRetItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RetItemCode=" + "'" + TxtRetItemCode.Text + "'";
                                }
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.ItemCode=" + "'" + TxtItemCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Operation", "a.OpCode", "b.OPerationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }

                            if (CmbProdSummary.Text == "Machine Details")
                            {
                                string str = "select distinct A.Operation,b.OPerationName from Tbl_MachineDt A,tbl_operation B,Tbl_MachineHd C where a.Operation=b.OperationCode ";
                                if (TxtMatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MaterialCode=" + "'" + TxtMatCode.Text + "'";
                                }
                                if (TxtCatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "c.CategoryCode=" + "'" + TxtCatCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Operation", "a.Operation", "b.OPerationName", this, "where", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                        
                    case "Category":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {
                            if (CmbProdSummary.Text == "Machine Category")
                            {
                                string str = "select distinct CategoryCode,CategoryName from Tbl_MacCategory";
                                SW.SWComSearch(str, "Category", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbProdSummary.Text == "BOM")
                            {
                                string str = "select distinct a.CategoryCode,a.CategoryName from Tbl_BOMDt A,Tbl_BOMHd B where a.PartCode=b.PartCode ";
                                if (TxtMatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MaterialCode=" + "'" + TxtMatCode.Text + "'";
                                }
                                if (TxtPartCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.PartCode=" + "'" + TxtPartCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Category", "a.CategoryCode", "a.CategoryName", this, "where", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbProdSummary.Text == "Machine Details")
                            {
                                string str = "select distinct a.CategoryCode,a.CategoryName from Tbl_MachineHd A,Tbl_MachineDt B where a.MachineCode=b.MachineCode ";
                                if (TxtMachineCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MachineCode=" + "'" + TxtMachineCode.Text + "'";
                                }
                                if (TxtOpCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.Operation=" + "'" + TxtOpCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Category", "a.CategoryCode", "a.CategoryName", this, "where", "Category Code", "Category Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Material":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "BOM")
                            {
                                string str = "select distinct a.MaterialCode,a.MaterialName from Tbl_BOMDt A,Tbl_BOMHd B where a.PartCode=b.PartCode ";
                                if (TxtCatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CategoryCode=" + "'" + TxtCatCode.Text + "'";
                                }
                                if (TxtPartCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.PartCode=" + "'" + TxtPartCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Material", "a.MaterialCode", "a.MaterialName", this, "where", "Material Code", "Material Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Machine":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "Machine Details")
                            {
                                string str = "select distinct a.MachineCode,a.MachineName from Tbl_MachineHd A,Tbl_MachineDt B where a.MachineCode = b.MachineCode ";
                                if (TxtCatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CategoryCode=" + "'" + TxtCatCode.Text + "'";
                                }
                                if (TxtOpCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.Operation=" + "'" + TxtOpCode.Text + "'";
                                }
                                SW.SWComSearch(str, "Machine", "a.MachineCode", "a.MachineName", this, "where", "Machine Code", "Machine Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Item":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "Sticker Configuration")
                            {
                                string str = "select distinct a.ItemCode,b.ItemName from Tbl_StickerConfig A,ViwItem b Where MainGroup = 'FG' and a.ItemCode=b.ItemCode";
                                if (TxtSubGroupCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.SubGroup= " + "'" + TxtSubGroupCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            if (CmbProdSummary.Text == "Mould Details")
                            {
                                string str = "select distinct ProductCode,ProductName from tbl_mouldproductdt where 1=1 ";
                                if (TxtMouldCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "MouldNo= " + "'" + TxtMouldCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Item", "ProductCode", "ProductName", this, "where", "Product Code", "Product Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            
                            if (CmbProdSummary.Text == "FlowProcess")
                            {
                                string str = "select distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_FlowProcessDt A,Tbl_ItemHd B where a.ItemCode=b.ItemCode";
                                if (TxtRetItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.RetItemCode= " + "'" + TxtRetItemCode.Text + "'";
                                }
                                if (TxtOpCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.OpCode= " + "'" + TxtOpCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "SubGroup":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "Sticker Configuration")
                            {
                                string str = "select distinct a.SubGroupCode,a.SubGroupName from Tbl_ItemSubGroup A,ViwItem B where a.SubGroupCode=b.SubGroup and a.MainGroupCode='FG' ";
                            
                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode= " + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "SubGroup", "SubGroupCode", "SubGroupName", this, "where", "Sub Group Code", "Sub Group Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "Mould":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "Mould Details")
                            {
                                string str = "select distinct a.MouldNo,a.MouldName from Tbl_MouldHt A,tbl_mouldproductdt B where a.MouldNo=b.MouldNo";

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ProductCode= " + "'" + TxtItemCode.Text + "'";
                                }

                                SW.SWComSearch(str, "Mould", "a.MouldNo", "a.MouldName", this, "where", "Mould No", "Mould Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "RetItemCode":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "FlowProcess")
                            {
                                string str = "select distinct a.RetItemCode,a.RetItemName from Tbl_FlowProcessDt A,Tbl_FlowProcessHd B where a.ItemCode=b.ItemCode";

                                if (TxtItemCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "b.ItemCode= " + "'" + TxtItemCode.Text + "'";
                                }
                                if (TxtOpCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.OpCode= " + "'" + TxtOpCode.Text + "'";
                                }

                                SW.SWComSearch(str, "RetItemCode", "a.RetItemCode", "a.RetItemName", this, "where", "Ret Item Code ", "Ret Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
                        }
                        break;
                    case "PartCode":
                        if (CmbProdSummary.Text != "" && CmbProdSummary.Text != null)
                        {

                            if (CmbProdSummary.Text == "BOM")
                            {
                                string str = "select distinct a.PartCode,c.ItemName,c.CustomerPartNo from Tbl_BOMDt A,Tbl_BOMHd B,Tbl_ItemHd c where a.PartCode=b.PartCode and b.PartCode=c.ItemCode ";
                                if (TxtCatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.CategoryCode=" + "'" + TxtCatCode.Text + "'";
                                }
                                if (TxtMatCode.Text != "")
                                {
                                    str = str + " " + "and" + " " + "a.MaterialCode=" + "'" + TxtMatCode.Text + "'";
                                }
                                SW.SWComSearch(str, "PartCode", "a.PartCode", "c.ItemName", this, "where", "Part Code", "Part Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select  type");
                            return;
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


        private void FrmProductionSummaryRpt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {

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

        private void CmbProdSummary_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtOpCode.Clear();
            TxtOpName.Clear();
            TxtMouldCode.Clear();
            TxtMouldName.Clear();
            TxtMatCode.Clear();
            TxtMatName.Clear();
            TxtItemCode.Clear();
            TxtItemName.Clear();
            TxtPartCode.Clear();
            TxtPartName.Clear();
            TxtMachineCode.Clear();
            TxtMachineName.Clear();
            TxtCatCode.Clear();
            TxtCatName.Clear();
            TxtSubGroupCode.Clear();
            TxtSubGroupName.Clear();
            TxtRetItemCode.Clear();
            TxtRetItemName.Clear();
            GrdProdSummary.Rows.Count = 0;
            GrdProdSummary.Rows.Count = 1;
            GrdProdSummary.Rows.Fixed = 1;
            GrdInner.Rows.Count = 0;
            GrdInner.Rows.Count = 1;
            GrdInner.Rows.Fixed = 1;
            GrdInner.Visible = false;
            if (CmbProdSummary.Text == "Operation")
            {
                TxtOpCode.Visible = true;
                TxtOpName.Visible = true;
                label2.Visible = true;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label13.Visible = false;
                TxtMachineCode.Visible = false;
                TxtMachineName.Visible = false;
                label17.Visible = false;
                TxtCatCode.Visible = false;
                TxtCatName.Visible = false;
                label5.Visible = false;
                TxtMatCode.Visible = false;
                TxtMatName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtMouldCode.Visible = false;
                TxtMouldName.Visible = false;
                label15.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label19.Visible = false;
                TxtMouldCode.Clear();
                TxtMouldName.Clear();

            }
            if (CmbProdSummary.Text == "FlowProcess")
            {
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label11.Visible = true;
                TxtRetItemCode.Visible = true;
                TxtRetItemName.Visible = true;
                label19.Visible = true;
                TxtOpCode.Visible = true;
                TxtOpName.Visible = true;
                label2.Visible = true;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label13.Visible = false;
                TxtMachineCode.Visible = false;
                TxtMachineName.Visible = false;
                label17.Visible = false;
                TxtCatCode.Visible = false;
                TxtCatName.Visible = false;
                label5.Visible = false;
                TxtMatCode.Visible = false;
                TxtMatName.Visible = false;
                label9.Visible = false;
                TxtMouldCode.Visible = false;
                TxtMouldName.Visible = false;
                label15.Visible = false;
                TxtOpCode.Clear();
                TxtOpName.Clear();
                TxtMouldCode.Clear();
                TxtMouldName.Clear();
            }
            if (CmbProdSummary.Text == "BOM")
            {
                TxtOpCode.Visible = false;
                TxtOpName.Visible = false;
                label2.Visible = false;
                TxtPartCode.Visible = true;
                TxtPartName.Visible = true;
                label7.Visible = true;
                TxtCatCode.Visible = true;
                TxtCatName.Visible = true;
                label5.Visible = true;
                TxtMatCode.Visible = true;
                TxtMatName.Visible = true;
                label9.Visible = true;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label13.Visible = false;
                TxtMachineCode.Visible = false;
                TxtMachineName.Visible = false;
                label17.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtMouldCode.Visible = false;
                TxtMouldName.Visible = false;
                label15.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label19.Visible = false;
                TxtMouldCode.Clear();
                TxtMouldName.Clear();
            }
            if (CmbProdSummary.Text == "Machine Category")
            {
                TxtCatCode.Visible = true;
                TxtCatName.Visible = true;
                label5.Visible = true;
                TxtMatCode.Visible = false;
                TxtMatName.Visible = false;
                label9.Visible = false;
                TxtOpCode.Visible = false;
                TxtOpName.Visible = false;
                label2.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label13.Visible = false;
                TxtMachineCode.Visible = false;
                TxtMachineName.Visible = false;
                label17.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtMouldCode.Visible = false;
                TxtMouldName.Visible = false;
                label15.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label19.Visible = false;
                TxtCatCode.Clear();
                TxtCatName.Clear();
                TxtMouldCode.Clear();
                TxtMouldName.Clear();


            }
            if (CmbProdSummary.Text == "Machine Details")
            {
                TxtCatCode.Visible = true;
                TxtCatName.Visible = true;
                label5.Visible = true;
                TxtMachineCode.Visible = true;
                TxtMachineName.Visible = true;
                label17.Visible = true;
                TxtOpCode.Visible = true;
                TxtOpName.Visible = true;
                label2.Visible = true;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label13.Visible = false;
                TxtMatCode.Visible = false;
                TxtMatName.Visible = false;
                label9.Visible = false;
                TxtItemCode.Visible = false;
                TxtItemName.Visible = false;
                label11.Visible = false;
                TxtMouldCode.Visible = false;
                TxtMouldName.Visible = false;
                label15.Visible = false;
                TxtRetItemCode.Visible = false;
                label19.Visible = false;
                TxtRetItemName.Visible = false;
                TxtCatCode.Clear();
                TxtCatName.Clear();
                TxtOpCode.Clear();
                TxtOpName.Clear();
                TxtMouldCode.Clear();
                TxtMouldName.Clear();

            }
            if (CmbProdSummary.Text == "Mould Details")
            {
                TxtMouldCode.Visible = true;
                TxtMouldName.Visible = true;
                label15.Visible = true;
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label11.Visible = true;
                TxtOpCode.Visible = false;
                TxtOpName.Visible = false;
                label2.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label7.Visible = false;
                TxtSubGroupCode.Visible = false;
                TxtSubGroupName.Visible = false;
                label13.Visible = false;
                TxtMachineCode.Visible = false;
                TxtMachineName.Visible = false;
                label17.Visible = false;
                TxtCatCode.Visible = false;
                TxtCatName.Visible = false;
                label5.Visible = false;
                TxtMatCode.Visible = false;
                TxtMatName.Visible = false;
                label9.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label19.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtMouldCode.Clear();
                TxtMouldName.Clear();
            }
            if (CmbProdSummary.Text == "Sticker Configuration")
            {
                TxtItemCode.Visible = true;
                TxtItemName.Visible = true;
                label11.Visible = true;
                TxtSubGroupCode.Visible = true;
                TxtSubGroupName.Visible = true;
                label13.Visible = true;
                TxtOpCode.Visible = false;
                TxtOpName.Visible = false;
                label2.Visible = false;
                TxtPartCode.Visible = false;
                TxtPartName.Visible = false;
                label7.Visible = false;
                TxtMachineCode.Visible = false;
                TxtMachineName.Visible = false;
                label17.Visible = false;
                TxtCatCode.Visible = false;
                TxtCatName.Visible = false;
                label5.Visible = false;
                TxtMatCode.Visible = false;
                TxtMatName.Visible = false;
                label9.Visible = false;
                TxtMouldCode.Visible = false;
                TxtMouldName.Visible = false;
                label15.Visible = false;
                TxtRetItemCode.Visible = false;
                TxtRetItemName.Visible = false;
                label19.Visible = false;
                TxtItemCode.Clear();
                TxtItemName.Clear();
                TxtMouldCode.Clear();
                TxtMouldName.Clear();
            }
        }

        private void TxtCatCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtCatCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Category");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCatCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartCode_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("PartCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("PartCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("PartCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMatCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMatCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMatCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtPartCode_Enter(object sender, EventArgs e)
        {
            label6.Visible = true;
        }

        private void TxtPartCode_Leave(object sender, EventArgs e)
        {
            label6.Visible = false;
        }

        private void TxtMatCode_Enter(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtMatCode_Leave(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtCatCode_Enter(object sender, EventArgs e)
        {
            label1.Visible = true;
        }

        private void TxtCatCode_Leave(object sender, EventArgs e)
        {
            label1.Visible = false;
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSubGroupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("SubGroup");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtSubGroupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("SubGroup");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSubGroupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SubGroup");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            label10.Visible = false;
        }

        private void TxtSubGroupCode_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
        }

        private void TxtSubGroupCode_Leave(object sender, EventArgs e)
        {
            label12.Visible = false;
        }

        private void TxtMouldCode_Enter(object sender, EventArgs e)
        {
            label14.Visible = true;
        }

        private void TxtMouldCode_Leave(object sender, EventArgs e)
        {
            label14.Visible = false;
        }

        private void TxtMouldCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("Mould");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMouldCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Mould");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMouldCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Mould");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMachineCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMachineCode_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Machine");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtMachineCode_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtMachineCode_Enter(object sender, EventArgs e)
        {
            label16.Visible = true;
        }

        private void TxtMachineCode_Leave(object sender, EventArgs e)
        {
            label16.Visible = false;
        }

        private void TxtRetItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    Callsearch("RetItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtRetItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("RetItemCode");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                            FrmV.ShowDialog(this);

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
                    MessageBox.Show("Please Select  Type");
                    return;
                }
                e.Handled = true;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbProdSummary.Text != "")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("RetItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionSummary");
                        FrmV.ShowDialog(this);
                        e.Handled = true;

                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Please Select  Type");
                    return;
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

        private void TxtRetItemCode_Enter(object sender, EventArgs e)
        {
            label18.Visible = true;
        }

        private void TxtRetItemCode_Leave(object sender, EventArgs e)
        {
            label18.Visible = false;

        }

        private void FrmProductionSummaryRpt_FormClosing_1(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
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

        private void FrmProductionSummaryRpt_Load(object sender, EventArgs e)
        {
            GrdInner.Visible = false;

            DtData5.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData5.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData5.Columns.Add(new DataColumn("CategoryCode", typeof(String)));
            DtData5.Columns.Add(new DataColumn("CategoryName", typeof(String)));
            DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
            DtData5.Columns.Add(new DataColumn("MaterialName", typeof(String)));
            DtData5.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData5.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData5.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData5.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData5.Columns.Add(new DataColumn("Quantity", typeof(Double)));
            DtData5.Columns.Add(new DataColumn("Length", typeof(Double)));
            DtData5.Columns.Add(new DataColumn("Width", typeof(Double)));
            DtData5.Columns.Add(new DataColumn("BOMNo", typeof(String)));
            DtData5.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData5.Columns.Add(new DataColumn("Reference", typeof(String)));
            DtData5.Columns.Add(new DataColumn("Click", typeof(int)));

            DtData5Click.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("CategoryCode", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("CategoryName", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("MaterialName", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("UserId", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("EntryDate", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("Quantity", typeof(Double)));
            DtData5Click.Columns.Add(new DataColumn("Length", typeof(Double)));
            DtData5Click.Columns.Add(new DataColumn("Width", typeof(Double)));
            DtData5Click.Columns.Add(new DataColumn("BOMNo", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("Reference", typeof(String)));
            DtData5Click.Columns.Add(new DataColumn("Click", typeof(int)));

        }

        private void GrdProdSummary_Click(object sender, EventArgs e)
        {
           
        }

        private void GrdProdSummary_MouseClick(object sender, MouseEventArgs e)
        {
            if (CmbProdSummary.Text == "BOM")
            {
                if (e.Button == System.Windows.Forms.MouseButtons.Right)
                {
                    GrdInner.Visible = true;
                    LoadReport1();
                }
                else
                {
                    GrdInner.Visible = false;
                }

                //DtData5.Rows.Clear();
                //DtAllocate5.Rows.Clear();
                //DtData5Click.Rows.Clear();
                //DtAllocate5Click.Rows.Clear();

                //for (int i = 0; i < GrdInner.Rows.Count - 1; i++)
                //{
                //    //if (Convert.ToBoolean(GrdInner[i + 1, 17]) == false)
                //    //{
                //    DRow5 = DtData5.NewRow();
                //    DRow5["PartCode"] = Convert.ToString(GrdInner[i + 1, 1]);
                //    DRow5["ItemName"] = Convert.ToString(GrdInner[i + 1, 2]);
                //    DRow5["CategoryCode"] = Convert.ToString(GrdInner[i + 1, 3]);
                //    DRow5["CategoryName"] = Convert.ToString(GrdInner[i + 1, 4]);
                //    DRow5["MaterialCode"] = Convert.ToString(GrdInner[i + 1, 5]);
                //    DRow5["MaterialName"] = Convert.ToString(GrdInner[i + 1, 6]);
                //    DRow5["UserId"] = Convert.ToString(GrdInner[i + 1, 7]);
                //    DRow5["EntryDate"] = Convert.ToString(GrdInner[i + 1, 8]);
                //    DRow5["Standard"] = Convert.ToString(GrdInner[i + 1, 9]);
                //    DRow5["Grade"] = Convert.ToString(GrdInner[i + 1, 10]);
                //    DRow5["Quantity"] = Convert.ToDouble(GrdInner[i + 1, 11]);
                //    DRow5["Length"] = Convert.ToDouble(GrdInner[i + 1, 12]);
                //    DRow5["Width"] = Convert.ToDouble(GrdInner[i + 1, 13]);
                //    DRow5["BOMNo"] = Convert.ToString(GrdInner[i + 1, 14]);
                //    DRow5["UOM"] = Convert.ToString(GrdInner[i + 1, 15]);
                //    DRow5["Reference"] = Convert.ToString(GrdInner[i + 1, 16]);
                //    DRow5["Click"] = Convert.ToBoolean(GrdInner[i + 1, 17]);

                //    DtData5.Rows.Add(DRow5);
                //    DtAllocate5 = DtData5;
                //    //}

                //}
            }
        }

        private void GrdInner_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void GrdInner_MouseClick(object sender, MouseEventArgs e)
        {


            if (CmbProdSummary.Text == "BOM")
            {
                //DtData5.Rows.Clear();
                //DtAllocate5.Rows.Clear();
                //DtData5Click.Rows.Clear();
                //DtAllocate5Click.Rows.Clear();

                //for (int i = 0; i < GrdInner.Rows.Count - 1; i++)
                //{
                if (GrdInner.RowSel == 1)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[1][2]) == false)
                    {
                        GrdProdSummary.Cols[1].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[1][2]) == true)
                    {
                        GrdProdSummary.Cols[1].Visible = false;
                    }
                }

                if (GrdInner.RowSel == 2)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[2][2]) == false)
                    {
                        GrdProdSummary.Cols[2].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[2][2]) == true)
                    {
                        GrdProdSummary.Cols[2].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 3)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[3][2]) == false)
                    {
                        GrdProdSummary.Cols[3].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[3][2]) == true)
                    {
                        GrdProdSummary.Cols[3].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 4)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[4][2]) == false)
                    {
                        GrdProdSummary.Cols[4].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[4][2]) == true)
                    {
                        GrdProdSummary.Cols[4].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 5)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[5][2]) == false)
                    {
                        GrdProdSummary.Cols[5].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[5][2]) == true)
                    {
                        GrdProdSummary.Cols[5].Visible = false;
                    }
                }

                if (GrdInner.RowSel == 6)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[6][2]) == false)
                    {
                        GrdProdSummary.Cols[6].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[6][2]) == true)
                    {
                        GrdProdSummary.Cols[6].Visible = false;
                    }
                }

                if (GrdInner.RowSel == 7)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[7][2]) == false)
                    {
                        GrdProdSummary.Cols[7].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[7][2]) == true)
                    {
                        GrdProdSummary.Cols[7].Visible = false;
                    }
                }

                if (GrdInner.RowSel == 8)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[8][2]) == false)
                    {
                        GrdProdSummary.Cols[8].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[8][2]) == true)
                    {
                        GrdProdSummary.Cols[8].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 9)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[9][2]) == false)
                    {
                        GrdProdSummary.Cols[9].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[9][2]) == true)
                    {
                        GrdProdSummary.Cols[9].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 10)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[10][2]) == false)
                    {
                        GrdProdSummary.Cols[10].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[10][2]) == true)
                    {
                        GrdProdSummary.Cols[10].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 11)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[11][2]) == false)
                    {
                        GrdProdSummary.Cols[11].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[11][2]) == true)
                    {
                        GrdProdSummary.Cols[11].Visible = false;
                    }
                }



                if (GrdInner.RowSel == 12)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[12][2]) == false)
                    {
                        GrdProdSummary.Cols[12].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[12][2]) == true)
                    {
                        GrdProdSummary.Cols[12].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 13)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[13][2]) == false)
                    {
                        GrdProdSummary.Cols[13].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[13][2]) == true)
                    {
                        GrdProdSummary.Cols[13].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 14)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[14][2]) == false)
                    {
                        GrdProdSummary.Cols[14].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[14][2]) == true)
                    {
                        GrdProdSummary.Cols[14].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 15)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[15][2]) == false)
                    {
                        GrdProdSummary.Cols[15].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[15][2]) == true)
                    {
                        GrdProdSummary.Cols[15].Visible = false;
                    }
                }


                if (GrdInner.RowSel == 16)
                {
                    if (Convert.ToBoolean(GrdInner.Rows[16][2]) == false)
                    {
                        GrdProdSummary.Cols[16].Visible = true;
                    }
                    else if (Convert.ToBoolean(GrdInner.Rows[16][2]) == true)
                    {
                        GrdProdSummary.Cols[16].Visible = false;
                    }
                }
                
                ////if (Convert.ToBoolean(GrdInner[i + 1, 17]) == false)
                ////{
                //DRow5 = DtData5.NewRow();
                //DRow5["PartCode"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["ItemName"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["CategoryCode"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["CategoryName"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["MaterialCode"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["MaterialName"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["UserId"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["EntryDate"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["Standard"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["Grade"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["Quantity"] = Convert.ToDouble(GrdInner[i + 1, 1]);
                //DRow5["Length"] = Convert.ToDouble(GrdInner[i + 1, 1]);
                //DRow5["Width"] = Convert.ToDouble(GrdInner[i + 1, 1]);
                //DRow5["BOMNo"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["UOM"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["Reference"] = Convert.ToString(GrdInner[i + 1, 1]);
                //DRow5["Click"] = Convert.ToBoolean(GrdInner[i + 1, 1]);

                //DtData5.Rows.Add(DRow5);
                //DtAllocate5 = DtData5;
                ////}
                //}
                //if (DtData5.Rows.Count > 0)
                //{
                //    for (int i = 0; i < DtData5.Rows.Count; i++)
                //    {

                //        if (Convert.ToBoolean(DtData5.Rows[i]["Click"]) == false)
                //        {
                //            //if (DtData5.Rows[i]["Click"].ToString() == "0")
                //            //{
                //            //    DRow5Click = DtData5Click.NewRow();

                //            //    DRow5Click["PartCode"] = DtData5.Rows[i]["PartCode"].ToString();
                //            //    DRow5Click["ItemName"] = DtData5.Rows[i]["ItemName"].ToString();
                //            //    DRow5Click["CategoryCode"] = DtData5.Rows[i]["CategoryCode"].ToString();
                //            //    DRow5Click["CategoryName"] = DtData5.Rows[i]["CategoryName"].ToString();
                //            //    DRow5Click["MaterialCode"] = DtData5.Rows[i]["MaterialCode"].ToString();
                //            //    DRow5Click["MaterialName"] = DtData5.Rows[i]["MaterialName"].ToString();
                //            //    DRow5Click["UserId"] = DtData5.Rows[i]["UserId"].ToString();
                //            //    DRow5Click["EntryDate"] = Convert.ToDateTime(DtData5.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                //            //    DRow5Click["Standard"] = DtData5.Rows[i]["Standard"].ToString();
                //            //    DRow5Click["Grade"] = DtData5.Rows[i]["Grade"].ToString();
                //            //    DRow5Click["Quantity"] = DtData5.Rows[i]["Quantity"].ToString();
                //            //    DRow5Click["Length"] = DtData5.Rows[i]["Length"].ToString();
                //            //    DRow5Click["Width"] = DtData5.Rows[i]["Width"].ToString();
                //            //    DRow5Click["BOMNo"] = DtData5.Rows[i]["BOMNo"].ToString();
                //            //    DRow5Click["UOM"] = DtData5.Rows[i]["UOM"].ToString();
                //            //    DRow5Click["Reference"] = DtData5.Rows[i]["Reference"].ToString();

                //            //    DtData5Click.Rows.Add(DRow5Click);
                //            //    DtAllocate5Click = DtData5Click;
                //            //}
                //        }


                //    }
                //    if (DtData5Click.Rows.Count > 0)
                //    {
                //        GrdProdSummary.Rows.Count = 1;

                //        for (int m = 0; m < DtData5Click.Rows.Count; m++)
                //        {

                //            //GrdProdSummary.Rows.Add();
                //            //GrdProdSummary[m + 1, 1] = DtData5Click.Rows[m]["PartCode"].ToString();
                //            //GrdProdSummary[m + 1, 2] = DtData5Click.Rows[m]["ItemName"].ToString();
                //            //GrdProdSummary[m + 1, 3] = DtData5Click.Rows[m]["CategoryCode"].ToString();
                //            //GrdProdSummary[m + 1, 4] = DtData5Click.Rows[m]["CategoryName"].ToString();
                //            //GrdProdSummary[m + 1, 5] = DtData5Click.Rows[m]["MaterialCode"].ToString();
                //            //GrdProdSummary[m + 1, 6] = DtData5Click.Rows[m]["MaterialName"].ToString();
                //            //GrdProdSummary[m + 1, 7] = DtData5Click.Rows[m]["UserId"].ToString();
                //            //GrdProdSummary[m + 1, 8] = Convert.ToDateTime(DtData5Click.Rows[m]["EntryDate"]).ToString("dd/MM/yyyy");
                //            //GrdProdSummary[m + 1, 9] = DtData5Click.Rows[m]["Standard"].ToString();
                //            //GrdProdSummary[m + 1, 10] = DtData5Click.Rows[m]["Grade"].ToString();
                //            //GrdProdSummary[m + 1, 11] = DtData5Click.Rows[m]["Quantity"].ToString();
                //            //GrdProdSummary[m + 1, 12] = DtData5Click.Rows[m]["Length"].ToString();
                //            //GrdProdSummary[m + 1, 13] = DtData5Click.Rows[m]["Width"].ToString();
                //            //GrdProdSummary[m + 1, 14] = DtData5Click.Rows[m]["BOMNo"].ToString();
                //            //GrdProdSummary[m + 1, 15] = DtData5Click.Rows[m]["UOM"].ToString();
                //            //GrdProdSummary[m + 1, 16] = DtData5Click.Rows[m]["Reference"].ToString();
                //        }



                //    }

                SW.SWRowHeaderNocomp(GrdProdSummary);
                GrdProdSummary.AutoSizeCols();
            }
            GrdInner.Visible = false;
        }
              
    }
}
