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
    public partial class FrmPackingListNew : Form
    {
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        SWOTCommon SW = new SWOTCommon();
        int _intIncNo;
        private const int WM_NCLBUTTONDBLCLK = 0xA3;
        const int WM_SYSCOMMAND = 0x0112;
        const int SC_MOVE = 0xF010;
        DataTable DtInsert1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataRow DRow1 = null;

        public FrmPackingListNew()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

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

        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);

            }

        }
        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_PackingslipHd", "Inc_No", "LocationCode", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtPurIndNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtAccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
                txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            if (TxtInvNo.Text != "")
            {
                Double a = Convert.ToDouble(SW.SWGet_SumQty("Qty", "Tbl_ExportInvDt", "ExportInvoiceNo", TxtInvNo.Text));
                Double b = Convert.ToDouble(SW.SWGet_SumQty("Qty", "ViwPackingExpInvoicetempQty", "ExportInvoiceNo", TxtInvNo.Text));
                if (b < a)
                {
                    MessageBox.Show("WoNo Qty Is mismatched");
                    return;
                }
            }

            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PackageNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Length", typeof(double)));
            DtData.Columns.Add(new DataColumn("Width", typeof(double)));
            DtData.Columns.Add(new DataColumn("Height", typeof(double)));
            DtData.Columns.Add(new DataColumn("NetWt", typeof(double)));
            DtData.Columns.Add(new DataColumn("GrossWt", typeof(double)));
            DtData.Columns.Add(new DataColumn("MaterialWt", typeof(double)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("FgItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MarksOnPack", typeof(string)));
            DtData.Columns.Add(new DataColumn("Thickness", typeof(string)));
            DtData.Columns.Add(new DataColumn("NoofSteel", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemPnItemSize", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemNos", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            for (int i = 0; i < FlexPackingSlipNew.Rows.Count - 2; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["PackageNo"] = Convert.ToString(FlexPackingSlipNew[i + 2, 1]);
                DRow["Length"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 3]);
                DRow["Width"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 4]);
                DRow["Height"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 5]);
                DRow["NetWt"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 6]);
                DRow["GrossWt"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 7]);
                DRow["MaterialWt"] = Convert.ToDouble(FlexPackingSlipNew[i + 2, 8]);
                DRow["Remarks"] = Convert.ToString(FlexPackingSlipNew[i + 2, 9]);
                DRow["FgItemCode"] = Convert.ToString(FlexPackingSlipNew[i + 2, 10]);
                DRow["MarksOnPack"] = Convert.ToString(FlexPackingSlipNew[i + 2, 11]);
                DRow["Thickness"] = Convert.ToString(FlexPackingSlipNew[i + 2, 12]);
                DRow["NoofSteel"] = Convert.ToString(FlexPackingSlipNew[i + 2, 13]);
                DRow["Qty"] = Convert.ToString(FlexPackingSlipNew[i + 2, 14]);
                DRow["ItemPnItemSize"] = Convert.ToString(FlexPackingSlipNew[i + 2, 15]);
                DRow["ItemNos"] = Convert.ToString(FlexPackingSlipNew[i + 2, 16]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate1 = DtData1;
            DtInsert = BL.PackingSlip(com, txtAccyr.Text, txtDt.Text, txtPurIndNo.Text, TxtLocationCode.Text,
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, TxtDespatchPlanNo.Text, TxtPlanDt.Text, TxtCustcode.Text, TxtCustName.Text, DtAllocate1,TxtModeOfTransport.Text,TxtVehNo.Text,TxtPayment.Text,TxtInvNo.Text,TxtInvDate.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show(com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    string strFormula = "({Tbl_PackingslipHd.EntryNo} = '" + com.ToString() + "')";
                    FrmRptView frmrep1 = new FrmRptView("Reports\\PackingList.rpt", strFormula, "all", "", "", 0, "");
                    frmrep1.Show();

                }
                FlexPackingSlipNew.Rows.Count = 1;
                FlexPackingSlipNew.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Packing Slip");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                GrdPlan.Rows.Count = 1;
                //FillGrid();
                //filter();



                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtLocationCode.Focus();
            }
           
           
             else
            {
                if (SW.ValidateForm(this))
                {
                    if ((SW.SWFlxGridValidate(FlexPackingSlipNew)))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);

                        }
                    }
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

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        if (TxtDespatchPlanNo.Text != "")
                        {
                            if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                            {
                                int CurrentRow = FlexPackingSlipNew.Row;
                                String MouldNo = Convert.ToString(FlexPackingSlipNew[CurrentRow, 10]);
                                SW.SWComSearch("Select WoNo,PartNo,PartName from ViWProjectBom Where 1=1 and InternalItemCode='" + MouldNo + "'", "Item", "WoNo", "PartNo", this, "", "WorkOrderNo", "PartNo", "Asc", "PartName", "Part Name", "", "", "", "", "", "", "", "", "", 0, "");
                            }
                            else

                            {
                                SW.SWComSearch("Select WoNo,PartNo,PartName,FinishedQuantity,UOM from viwPackinWrkPnd Where 1=1 and planNo='" + TxtDespatchPlanNo.Text + "'", "Item", "WoNo", "PartNo", this, "", "WorkOrderNo", "PartNo", "Asc", "PartName", "Part Name", "FinishedQuantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        else if (TxtInvNo.Text != "")
                        {
                            SW.SWComSearch("Select WoNo,PartNo,PartName,FinishedQuantity from ViwPackingExpInvoicetemp Where 1=1 and ExportInvoiceNo='" + TxtInvNo.Text + "'", "Item", "WoNo", "PartNo", this, "", "WorkOrderNo", "PartNo", "Asc", "PartName", "Part Name", "FinishedQuantity", "Quantity", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Edit":
                        SW.SWComSearch("Select a.EntryNo,a.Entry_Dt from [Tbl_Packingsliphd] A,[Tbl_PackingSlipDt] B Where a.EntryNo=b.EntryNo", "Edit", "a.EntryNo", "a.Entry_Dt", this, "Entry No", "Entry Date", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "DespatchPlanNo":
                        SW.SWComSearch("select distinct PlanNo,PlanDate  from viwPackinWrkPnd a  where 1=1", "DespatchPlanNo", "PlanNo", "PlanDate", this, "", "Despatch PlanNo", "Despatch PlanDate", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "InvoiceNo":
                        SW.SWComSearch("select distinct a.ExportInvoiceNo,a.ExportInvoiceDt from ViwPackingExpInvoice a  where 1=1", "InvoiceNo", "a.ExportInvoiceNo", "a.ExportInvoiceDt", this, "", "Export InvoiceNo", "Export InvoiceDate", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;
                        
                    case "Edit":
                        TxtSPackingNo.Text = FrmView.listvar;
                        break;
                    case "DespatchPlanNo":
                        //if (MdlAuto.CompanyName == "Kusakabe India Private Limited")
                        //{
                            TxtDespatchPlanNo.Text = FrmView.listvar;
                            TxtPlanDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                            TxtCustcode.Text = "C001";
                            TxtCustName.Text = "KUSAKABE ELECTRIC & MACHINERY CO. LTD";
                            TxtInvNo.Enabled = false;
                            DataTable dt = new DataTable();
                            dt = BL.SelectPackingSlip(FrmView.listvar, "FgItem");
                            int row = dt.Rows.Count;
                            int RowCount = FlexPackingSlipNew.RowSel;
                            if (row > 0)
                            {
                                for (int i = 0; i < row; i++)
                                {
                                    if (i > 0)
                                    {
                                        FlexPackingSlipNew.Rows.Add();
                                    }
                                    
                                    RowCount = FlexPackingSlipNew.Rows.Count;
                                    FlexPackingSlipNew[RowCount-1, 10] = Convert.ToString(dt.Rows[i]["FgItemCode"].ToString());
                                    //RowCount = FlexPackingSlipNew.Rows.Count + 1;
                                   
                                    
                                }
                                
                            }
                            break;

                    case "InvoiceNo":
                        TxtInvNo.Text = FrmView.listvar;
                        TxtInvDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtCustcode.Text = SW.SWGet_Name("CustomerCode", "Tbl_ExportInvHd", "ExportInvoiceNo", TxtInvNo.Text);
                        TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_ExportInvHd", "ExportInvoiceNo", TxtInvNo.Text);
                        TxtDespatchPlanNo.Enabled = false;
                        break;
                     
                    case "Item":

                        int CurRow = GrdPlan.RowSel;
                        if (SW.SWFlexGridCheckReaptedTwo(GrdPlan, FrmView.listvar, FrmView.ListSubVar,1,3))
                        {
                            GrdPlan[CurRow, 1] = FrmView.listvar;
                            GrdPlan[CurRow, 3] = FrmView.ListSubVar;
                            GrdPlan[CurRow, 4] = FrmView.ListSubVar1;
                            GrdPlan[CurRow, 5] = SW.SWGet_Name("UOM", "Tbl_Itemhd", "ItemCode", FrmView.ListSubVar);
                            //GrdPlan[CurRow, 6] = SW.SWGet_Name("TotalRetQty", "ViWProjectBomQ", "PartNo", FrmView.ListSubVar);
                            GrdPlan[CurRow, 6] = Convert.ToString(FrmView.ListSubVar2);
                        }

                        SW.SWRowHeaderNocomp(GrdPlan);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdFill()
        {
            FlexPackingSlipNew.Clear();
            FlexPackingSlipNew.Rows.Count = 3;
            FlexPackingSlipNew.Cols.Count = 17;
            FlexPackingSlipNew.AllowMerging = AllowMergingEnum.RestrictCols;
            FlexPackingSlipNew.AllowDragging = AllowDraggingEnum.Both;
            FlexPackingSlipNew.AllowFreezing = AllowFreezingEnum.Both;
            FlexPackingSlipNew.Rows[0].TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Rows[1].TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            FlexPackingSlipNew[0, 0] = "SL NO";
            FlexPackingSlipNew[1, 0] = "SL NO";
            FlexPackingSlipNew[0, 1] = "Package No";
            FlexPackingSlipNew[1, 1] = "Package No";
            FlexPackingSlipNew[0, 2] = "Item Details";
            FlexPackingSlipNew[1, 2] = "Item Details";
            FlexPackingSlipNew[0, 3] = "Package/Pallete Dimensions(Inch)";
            FlexPackingSlipNew[0, 4] = "Package/Pallete Dimensions(Inch)";
            FlexPackingSlipNew[0, 5] = "Package/Pallete Dimensions(Inch)";
            FlexPackingSlipNew[1, 3] = "Length";
            FlexPackingSlipNew[1, 4] = "Width";
            FlexPackingSlipNew[1, 5] = "Height";
            FlexPackingSlipNew[0, 6] = "Net Wt(KG)";
            FlexPackingSlipNew[1, 6] = "Per Box";
            FlexPackingSlipNew[0, 7] = "Gross Wt(KG)";
            FlexPackingSlipNew[1, 7] = "Per Box 1";
            FlexPackingSlipNew[0, 8] = "Material Wt(KG)";
            FlexPackingSlipNew[1, 8] = "Per Box 2";
            FlexPackingSlipNew[0, 9] = "Remarks";
            FlexPackingSlipNew[1, 9] = "Remarks";
            FlexPackingSlipNew[0, 10] = "FGItemCode";
            FlexPackingSlipNew[1, 10] = "FGItemCode";
            FlexPackingSlipNew[0, 11] = "Marks On Packages";
            FlexPackingSlipNew[1, 11] = "Marks On Packages";
            FlexPackingSlipNew[0, 12] = "ThickNess";
            FlexPackingSlipNew[1, 12] = "MM";
            FlexPackingSlipNew[0, 13] = "No Of Steel";
            FlexPackingSlipNew[1, 13] = "Pallets";
            FlexPackingSlipNew[0, 14] = "Qty";
            FlexPackingSlipNew[1, 14] = "Nos";
            FlexPackingSlipNew[0, 15] = "Item-Pn & Item Size";
            FlexPackingSlipNew[1, 15] = "Item-Pn & Item Size";
            FlexPackingSlipNew[0, 16] = "Item Nos";
            FlexPackingSlipNew[1, 16] = "Item Nos";
            //FlexPackingSlipNew[0, 12] = "DESPATCH NO";
            //FlexPackingSlipNew[1, 12] = "DESPATCH NO";

            FlexPackingSlipNew.Rows[0].AllowMerging = true;
            FlexPackingSlipNew.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Rows[1].AllowMerging = true;
            FlexPackingSlipNew.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[0].AllowMerging = true;
            FlexPackingSlipNew.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[1].AllowMerging = true;
            FlexPackingSlipNew.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[2].AllowMerging = true;
            FlexPackingSlipNew.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[3].AllowMerging = true;
            FlexPackingSlipNew.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[4].AllowMerging = true;
            FlexPackingSlipNew.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[5].AllowMerging = true;
            FlexPackingSlipNew.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[6].AllowMerging = true;
            FlexPackingSlipNew.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[7].AllowMerging = true;
            FlexPackingSlipNew.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[8].AllowMerging = true;
            FlexPackingSlipNew.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[9].AllowMerging = true;
            FlexPackingSlipNew.Cols[9].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[10].AllowMerging = true;
            FlexPackingSlipNew.Cols[10].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[11].AllowMerging = true;
            FlexPackingSlipNew.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[15].AllowMerging = true;
            FlexPackingSlipNew.Cols[15].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.Cols[16].AllowMerging = true;
            FlexPackingSlipNew.Cols[16].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //FlexPackingSlipNew.Cols[11].AllowMerging = true;
            //FlexPackingSlipNew.Cols[11].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //FlexPackingSlipNew.Cols[12].AllowMerging = true;
            //FlexPackingSlipNew.Cols[12].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            FlexPackingSlipNew.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;

            //FlexPackingSlipNew.AutoSizeCols();
            FlexPackingSlipNew.Cols[0].Width = 50;
            FlexPackingSlipNew.Cols[1].Width = 100;
            FlexPackingSlipNew.Cols[2].Width = 100;
            FlexPackingSlipNew.Cols[3].Width = 100;
            FlexPackingSlipNew.Cols[4].Width = 100;
            FlexPackingSlipNew.Cols[5].Width = 100;
            FlexPackingSlipNew.Cols[6].Width = 100;
            FlexPackingSlipNew.Cols[7].Width = 100;
            FlexPackingSlipNew.Cols[8].Width = 100;
            FlexPackingSlipNew.Cols[9].Width = 200; 
            FlexPackingSlipNew.Cols[10].Width = 300;
            FlexPackingSlipNew.Cols[11].Width = 300;
            FlexPackingSlipNew.Cols[15].Width = 300;
            FlexPackingSlipNew.Cols[16].Width = 300;

            FlexPackingSlipNew.Cols[2].Style.BackColor = Color.DarkGray;
            FlexPackingSlipNew.Cols[8].AllowEditing = false;
            FlexPackingSlipNew.Cols[2].AllowEditing = false;
          
            
        }
        private void FrmPackingListNew_Load(object sender, EventArgs e)
        {
            TxtLocationCode.Focus();
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            GrdFill();

            TxtInvNo.Enabled = true;
            TxtDespatchPlanNo.Enabled = true;

            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("PackageNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("WoNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("DespatchPlanno", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Unit", typeof(double)));
            DtData1.Columns.Add(new DataColumn("Total", typeof(double)));
            DtData1.Columns.Add(new DataColumn("Totaljpy", typeof(double)));
            DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
            txtDt.Text = Convert.ToString(SW.SWDateNow());
            FlexPackingSlipNew.Cols[2].AllowEditing = false;

            DataTable dt = BL.selectPackingTemp("Delete", DtData1, DtData1);
            CodeGen();

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                FrmV.ShowDialog(this);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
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
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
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

        public void DisplayHeaderTable(String PackingSlipNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectPackingSlip(PackingSlipNo, "Selecthd");
                if (dt.Rows.Count > 0)
                {
                       TxtDespatchPlanNo.Text = dt.Rows[0]["despatchPlanno"].ToString();
                       TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                       TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                       TxtCustcode.Text = dt.Rows[0]["CustomerCode"].ToString();
                       TxtCustName.Text = dt.Rows[0]["CustomerName"].ToString();
                       if (Convert.ToString(dt.Rows[0]["DespatchPlandt"]) == "")
                       {
                           TxtPlanDt.Text = "";
                       }
                       else
                       {
                           TxtPlanDt.Text = Convert.ToDateTime(dt.Rows[0]["DespatchPlandt"]).ToString("dd/MM/yyyy");
                       }

                       TxtDespatchPlanNo.Text = dt.Rows[0]["despatchPlanno"].ToString();
                       txtAccyr.Text = dt.Rows[0]["Accyr"].ToString();

                       if (Convert.ToString(dt.Rows[0]["Entry_Dt"]) == "")
                       {
                           txtDt.Text = "";
                       }
                       else
                       {
                           txtDt.Text = Convert.ToDateTime(dt.Rows[0]["Entry_Dt"]).ToString("dd/MM/yyyy");
                       }

                       TxtVehNo.Text = dt.Rows[0]["VehicleNo"].ToString();
                       TxtModeOfTransport.Text = dt.Rows[0]["ModeofShip"].ToString();
                       TxtVehNo.Text = dt.Rows[0]["VehicleNo"].ToString();

                       TxtPayment.Text = dt.Rows[0]["PaymentTerms"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayInnerTable(String PackingSlipNo)
        {
            DataTable Dt = new DataTable();
            Dt = BL.SelectPackingSlip(PackingSlipNo, "Selectinner");
            int row = Dt.Rows.Count;
            if (Dt.Rows.Count > 0)
            {
                DtData1 = Dt.Copy();
            }
        }
        private void DisplayDtTable(String PackingSlipNo)
        {
            try
            {
                //FlexPackingSlipNew.Rows.Count = 2;
                //GrdFill();


                DataTable Dt = new DataTable();
                Dt = BL.SelectPackingSlip(PackingSlipNo, "SelectDt");
                int row = Dt.Rows.Count;
                if (Dt.Rows.Count > 0)
                {
                    FlexPackingSlipNew.Rows.Count = 2;
                    for (int i = 0, y = 2; i < Dt.Rows.Count; i++, y++)
                    {
                        FlexPackingSlipNew.Rows.Add();
                        FlexPackingSlipNew[y, 1] = Dt.Rows[i]["PackageNo"].ToString();
                        FlexPackingSlipNew[y, 3] = Dt.Rows[i]["Length"].ToString();
                        FlexPackingSlipNew[y, 4] = Dt.Rows[i]["Width"].ToString();
                        FlexPackingSlipNew[y, 5] = Dt.Rows[i]["Height"].ToString();
                        FlexPackingSlipNew[y, 6] = Dt.Rows[i]["NetWt"].ToString();
                        FlexPackingSlipNew[y, 7] = Dt.Rows[i]["GrossWt"].ToString();
                        FlexPackingSlipNew[y, 8] = Dt.Rows[i]["MaterialWt"].ToString();
                        FlexPackingSlipNew[y, 9] = Dt.Rows[i]["Remarks"].ToString();
                        FlexPackingSlipNew[y, 10] = Dt.Rows[i]["Remarks"].ToString();
                        FlexPackingSlipNew[y, 11] = Dt.Rows[i]["MarksOnPack"].ToString();
                        FlexPackingSlipNew[y, 12] = Dt.Rows[i]["Thickness"].ToString();
                        FlexPackingSlipNew[y, 13] = Dt.Rows[i]["NoofSteel"].ToString();
                        FlexPackingSlipNew[y, 14] = Dt.Rows[i]["Qty"].ToString();
                        FlexPackingSlipNew[y, 15] = Dt.Rows[i]["ItemPnItemSize"].ToString();
                        FlexPackingSlipNew[y, 16] = Dt.Rows[i]["ItemNos"].ToString();
                        
                    }
                    SW.SWRowHeaderNocomp(FlexPackingSlipNew);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable dt = new DataTable();
            dt = BL.SelectPackingSlip("", "FillGrid");
            FlexGrdEPackingS.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                {
                    FlexGrdEPackingS.Rows.Add();
                    FlexGrdEPackingS[y, "PN"] = dt.Rows[i]["EntryNo"].ToString();
                    FlexGrdEPackingS[y, "Date"] = Convert.ToDateTime(dt.Rows[i]["Entry_Dt"]).ToString("dd/MM/yyyy");
                    FlexGrdEPackingS[y, "Despatchno"] = dt.Rows[i]["despatchPlanno"].ToString();
                  
                }
                SW.SWRowHeaderNocomp(FlexGrdEPackingS);
            }
        }
        private void FlexGrdPurIndNo_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdEPackingS.MouseRow > 0)
                {

                    for (int i = 0; i < FlexGrdEPackingS.Rows.Count - 1; i++)
                    {
                        int Selectedrow = FlexGrdEPackingS.Row;
                        if (Selectedrow >= 1)
                        {
                            if (Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]) != "")
                            {
                                if (FlexGrdEPackingS.ColSel == 4)
                                {
                                    SW.SetFunctionalrights("Marketing", "Packing Slip");
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                                    //string sp = (Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    //string[] sps;
                                    //sps = sp.Split("/".ToCharArray());
                                    //txtPurIndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));



                                    string sp = Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]);
                                    string[] no = sp.Split('/');
                                    txtPurIndNo.Text = no[0].Substring(no[0].Length - 5, 5);
                                    //txtPurIndNo.Text = Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]);
                                 
                                    txtDt.Text = Convert.ToString(FlexGrdEPackingS[Selectedrow, 2]);

                                    TxtDespatchPlanNo.Text = Convert.ToString(FlexGrdEPackingS[Selectedrow, 3]);
                                    DisplayHeaderTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayDtTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    DisplayInnerTable(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]));
                                    TblCtrlPurIndNote.SelectedTab = Add;
                                    SW.SWFormButtonStatus(this, "Update");
                                    FlexGrdEPackingS.Col = 1;
                                }
                                else if (FlexGrdEPackingS.ColSel == 5)
                                {
                                    SW.SetFunctionalrights("Marketing", "Packing Slip");
                                    if (MdlAuto.StrDelete == "0")
                                    {
                                        MessageBox.Show("Delete not allowed", CompanyName);
                                        return;
                                    }
                                      FlexGrdEPackingS.Col = 1;
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {

                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.SelectPackingSlip(Convert.ToString(FlexGrdEPackingS[Selectedrow, 1]),"Delete");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtSPackingNo.Clear();
                                                SW.SWCntrlsClear(this);
                                                StrAction = "Save";
                                                SW.SWFormButtonStatus(this, "Save");
                                                TxtLocationCode.Focus();
                                                FillGrid();
                                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                                FlexGrdEPackingS.Col = 1;
                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }

                                        }
                                    
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDespatchPlanNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("DespatchPlanNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDespatchPlanNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("DespatchPlanNo");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DespatchPlanNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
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

        private void TxtDespatchPlanNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSPackingSlipNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSPackingNo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.SelectPackingSlip(TxtSPackingNo.Text, "TextChange");
                    SW.SWRowHeaderNocomp(FlexGrdEPackingS);
                    FlexGrdEPackingS.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            FlexGrdEPackingS.Rows.Add();
                            FlexGrdEPackingS[y, "PN"] = dt.Rows[i]["EntryNo"].ToString();
                            FlexGrdEPackingS[y, "Date"] = dt.Rows[i]["Entry_Dt"].ToString();
                            FlexGrdEPackingS[y, "Despatchno"] = dt.Rows[i]["despatchPlanno"].ToString();
                        }
                        SW.SWRowHeaderNocomp(FlexPackingSlipNew);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void TblCtrlPurIndNote_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlPurIndNote.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    FillGrid();
                    CodeGen();
                }
                else
                {
                   
                    if (StrAction == "Cancel")
                    {
                        FlexPackingSlipNew.Rows.Count = 1;
                        FlexPackingSlipNew.Rows.Count = 2;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FillGrid();
                        CodeGen();
                         
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPackingSlipNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Edit");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPackingSlipNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Edit");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Edit");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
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
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                int SelectedRow = GrdPlan.Row;
                string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
               
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = TxtPackage.Text;
                        if (
                            DtData1.Rows[j - 1]["PackageNo"].ToString() == PartCode
                           )
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                        }
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void button1_Click_1(object sender, EventArgs e)
        {
            int SelectedRow = GrdPlan.Row;
            InnerDataDel(DtData1);
            DataRow DRow1 = null;
            string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
            String com1;
            if (TxtInvNo.Text != "")
            {
                com1 = TxtInvNo.Text;
            }
            else
            {
                com1 = TxtDespatchPlanNo.Text;
            }
            for (int i = 1; i < GrdPlan.Rows.Count; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["EntryNo"] = com.ToString();
                DRow1["PackageNo"] = TxtPackage.Text;
                DRow1["WoNo"] = Convert.ToString(GrdPlan[i, 1]);
                DRow1["DespatchPlanno"] = com1;
                DRow1["ItemCode"] = Convert.ToString(GrdPlan[i, 3]);
                DRow1["ItemName"] = Convert.ToString(GrdPlan[i, 4]);
                DRow1["UOM"] = Convert.ToString(GrdPlan[i, 5]);
                DRow1["Qty"] = Convert.ToDouble(GrdPlan[i, 6]);
                DRow1["Unit"] = Convert.ToDouble(GrdPlan[i, 7]);
                DRow1["Total"] = Convert.ToDouble(GrdPlan[i, 8]);
                DRow1["Totaljpy"] = Convert.ToDouble(GrdPlan[i, 9]);
                DRow1["SINO"] = Convert.ToInt32(i);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
            DataTable dt = BL.selectPackingTemp("Item", DtData1, DtData1);
            PanlWork.Visible = false;
            PanlWork.SendToBack();
            FlexPackingSlipNew.Visible = true;
            //Fun();
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = FlexPackingSlipNew.Row;
               
                    
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdPlan.Rows.Count = 1;
                        //GrdPlan.Rows.Count = 2;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["PackageNo"].ToString() == Convert.ToString(FlexPackingSlipNew[SelectedRow, 1])))
                            {
                                GrdPlan.Rows.Count += 1;
                                GrdPlan[GrdPlan.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["WoNo"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 3] = Convert.ToString(DataTab.Rows[inti]["ItemCode"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["ItemName"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["UOM"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 6] = Convert.ToString(DataTab.Rows[inti]["Qty"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 7] = Convert.ToString(DataTab.Rows[inti]["Unit"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 8] = Convert.ToString(DataTab.Rows[inti]["Total"]);
                                GrdPlan[GrdPlan.Rows.Count - 1, 9] = Convert.ToString(DataTab.Rows[inti]["Totaljpy"]);

                                intr += 1;
                            }
                            //else
                            //{
                            //    if (BtnSubmit.Text == "&Submit")
                            //    {
                            //        if (GrdPlan.Rows.Count == 1)
                            //        {
                            //            GrdPlan.Rows.Count = 2;
                            //        }
                            //    }
                            //}
                        }
                }
                   
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Subtotal()
        {
            try
            {
                Double _Qty, _Rate, _Amount, _GridAmount, _TotAmt = 0.00;
                String WONO, PartNo, _Qty1, _Qty2;
                for (int i = 1; i <= GrdPlan.Rows.Count - 1; i++)
                {
                    //WONO = Convert.ToString(GrdPlan[i, 1]);
                    //PartNo = Convert.ToString(GrdPlan[i , 3]);
                    //_Qty1 = (SW.SWGet_NameTwo("FinishedQuantity", "ViwPackingExpInvoice", "WoNo", WONO, "PartNo", PartNo));
                    //_Qty2 = Convert.ToString(GrdPlan[i , 6]);
                    _Qty = Convert.ToDouble(GrdPlan[i , 6]);
                    ////if (Convert.ToDouble(_Qty1) < Convert.ToDouble(_Qty2))
                    ////{
                    ////    MessageBox.Show("WoNo Qty is mismatched");
                    ////    return;
                    ////}
                    ////else
                    ////{
                    ////    _Qty = Convert.ToDouble(GrdPlan[i , 6]);
                    ////}
                    _Rate = Convert.ToDouble(GrdPlan[i , 7]);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    GrdPlan[i , 8] = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(GrdPlan[i , 8]);
                    _TotAmt = _TotAmt + _GridAmount;
                }
 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FlexPackingSlipNew_Click(object sender, EventArgs e)
        {
            try
            {
                if (FlexPackingSlipNew.RowSel >= 1)
                {
                    int SelectedRow = FlexPackingSlipNew.Row;
                    if (!string.IsNullOrEmpty(Convert.ToString(FlexPackingSlipNew[SelectedRow, 1])))
                    {
                        if (FlexPackingSlipNew.ColSel == 2)
                        {
                            TxtInnerEntry.Text = txtPurIndNo.Text;
                            TxtPackage.Text = Convert.ToString(FlexPackingSlipNew[SelectedRow,1]);

                            FlexPackingSlipNew.Visible = false;
                            PanlWork.Visible = true;
                            PanlWork.BringToFront();


                            var Results = from row in DtData1.AsEnumerable()
                                          where
                                              ((row.Field<String>("PackageNo") == Convert.ToString(FlexPackingSlipNew[SelectedRow, 1])))
                                          select row;
                            DataTable DTVocuher = new DataTable();
                            if (Results.Any())
                            {
                                DTVocuher = Results.CopyToDataTable();
                            }

                            if (DTVocuher.Rows.Count > 0)
                            {
                                FillInnerGrid(DtData1, "DtData1");
                                DataTable dt1 = BL.selectPackingTemp("Delete1", DtData1, DtData1);
                            }
                            //InnerDataDel(DtData1);
                            //if (DtData1.Rows.Count >= 1)
                            //{
                            //    FillInnerGrid(DtData1, "DtData1");
                            //}
                            else
                            {
                                GrdPlan.Rows.Count = 1;
                                GrdPlan.Rows.Count = 2;
                            }
                           
                        }
                    }
                }
            }

            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            PanlWork.Visible = false;
            PanlWork.SendToBack();
            FlexPackingSlipNew.Visible = true;

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                FlexPackingSlipNew.Rows.Count = 1;
                FlexPackingSlipNew.Rows.Count = 1;
                SW.SetFunctionalrights("Marketing", "Packing Slip");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                FlexPackingSlipNew.Rows.Count = 2;
                BtnSubmit.Enabled = true;
                txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtLocationCode.Focus();
                
            }
            
        }

        private void GrdPlan_DoubleClick(object sender, EventArgs e)
        {
            if (GrdPlan.ColSel == 1)
            {
                Callsearch("Item");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                FrmV.ShowDialog(this);

            }
        }

        private void GrdPlan_KeyDown(object sender, KeyEventArgs e)
        {

            int selectedRow = GrdPlan.Row;
            if (GrdPlan.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }

            if (e.KeyCode == Keys.F2)
            {
                if (GrdPlan.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdPlan);
                    SW.SWRowHeaderNocomp(GrdPlan);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdPlan);
                SW.SWRowHeaderNocomp(GrdPlan);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdPlan, GrdPlan.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdPlan);
            }



        }

        private void GrdPlan_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (GrdPlan.ColSel == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PackingList");
                    FrmV.ShowDialog(this);
                }
        }

        private void GrdPlan_Leave(object sender, EventArgs e)
        {
            label12.Visible = false;
            label10.Visible = false;
            label11.Visible = false;
            //Fun();
           
        }

        private void GrdPlan_Enter(object sender, EventArgs e)
        {
            label12.Visible = true;
            label10.Visible = true;
            label11.Visible = true;
        }

        private void FlexPackingSlipNew_LeaveCell(object sender, EventArgs e)
        {
            CalMattotal();
        }
        private void CalMattotal()
        {
          
            Double _Rate, _Amount, _GridAmount, _TotAmt, _AmorQty, _AmorRate, _AmorAmount, _GridAmorAmount, _TotAmorAmount, _EDAmt, _GridEDAmt, _SalesTaxAmt,
            _GridSalesTaxAmt, _SerTaxAmt, _GridSerTaxAmt, _PackAmount, _GridPackAmt, TotEDAmt, TotSalesTaxAmt, TotSerTaxAmt, TotPackAmt, TotAmt, GridTotAmt;
            _EDAmt = 0; _GridEDAmt = 0; _SalesTaxAmt = 0; _GridSalesTaxAmt = 0; _SerTaxAmt = 0; _GridSerTaxAmt = 0; _PackAmount = 0; _GridPackAmt = 0;
            _TotAmt = 0;
            _TotAmorAmount = 0; TotEDAmt = 0; TotSalesTaxAmt = 0; TotSerTaxAmt = 0; TotPackAmt = 0; GridTotAmt = 0; TotAmt = 0; GridTotAmt = 0;
            Double _Qty = 0;
            for (int i = 0; i < FlexPackingSlipNew.Rows.Count - 2; i++)
            {
                _Qty = Convert.ToDouble(FlexPackingSlipNew[i + 2, 6]);
                _Rate = Convert.ToDouble(FlexPackingSlipNew[i + 2, 7]);

                _AmorAmount = Convert.ToDouble(_Rate - _Qty);
                FlexPackingSlipNew[i + 2, 8] = Convert.ToDouble(_AmorAmount);

            }

           
        }

        private void GrdPlan_EnterCell(object sender, EventArgs e)
        {
            Subtotal();
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Marketing", "Packing Slip");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexPackingSlipNew.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    FlexPackingSlipNew.Rows.Count = 2;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    DataTable dt = BL.selectPackingTemp("Delete", DtData1, DtData1);
                 
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPackingListNew_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Packing Slip");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void TxtInvNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InvoiceNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("DespatchPlanNo");
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InvoiceNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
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

        private void TxtInvNo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void FlexPackingSlipNew_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexPackingSlipNew.Row;
            if (FlexPackingSlipNew.ColSel == 1)
            {
                //if (e.KeyCode != Keys.Escape)
                //{
                //    int keyCode = (int)Keys.F1;
                //    if ((int)e.KeyCode == keyCode)
                //    {
                //        Callsearch("Item");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PackingList");
                //        FrmV.ShowDialog(this);
                //    }
                //    else
                //    {
                //        e.SuppressKeyPress = false;
                //    }
                //}
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlexPackingSlipNew.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexPackingSlipNew);
                    SW.SWRowHeaderNocomp(FlexPackingSlipNew);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexPackingSlipNew);
                SW.SWRowHeaderNocomp(FlexPackingSlipNew);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexPackingSlipNew, FlexPackingSlipNew.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexPackingSlipNew);
            }

        }

        void Fun()
        {
            for (int i = 1; i <= GrdPlan.Rows.Count - 1; i++)
            {
                int Crrow = GrdPlan.Row;
                double _Qty3 = 0.00, _Qty4 = 0.00, _Qty5 = 0.00;
                String WONO, PartNo, _Qty1, _Qty2;
                WONO = Convert.ToString(GrdPlan[i, 1]);
                PartNo = Convert.ToString(GrdPlan[i, 3]);
                if (WONO != "")
                {
                    _Qty1 = (SW.SWGet_NameTwo("FinishedQuantity", "ViwPackingExpInvoicetemp", "WoNo", WONO, "PartNo", PartNo));

           //         DataTable ddt=new DataTable();
           //         if (DtData1.Rows.Count > 0)
           //         {

           //             ddt = DtData1.AsEnumerable()
           //.GroupBy(r => r.Field<String>("WoNo"))
           //.Select(g =>
           //{
           //    var row = DtData1.NewRow();
           //    row["Qty"] = g.Sum(r => r.Field<Double>("Qty"));
           //    return row;
           //}).CopyToDataTable();

           //         }
           //         if (ddt.Rows.Count > 0)
           //         {
           //             if (Convert.ToDouble(ddt.Rows[0]["Qty"]) > Convert.ToDouble(_Qty1))
           //             {
           //                 MessageBox.Show("WoNo Qty is mismatched");
           //                 (GrdPlan[i, 6]) = 0.00;
           //                 return;
           //                 PanlWork.Visible = true;
           //             }
           //         }
           //         else
           //         {
           //             if (Convert.ToString(GrdPlan[Crrow, 6]) != "")
           //             {
           //                 if (Convert.ToDouble(GrdPlan[Crrow, 6]) > Convert.ToDouble(_Qty1))
           //                 {
           //                     MessageBox.Show("WoNo Qty is mismatched");
           //                     (GrdPlan[i, 6]) = 0.00;
           //                     return;
           //                     PanlWork.Visible = true;
           //                 }

           //             }
           //         }



                    _Qty2 = Convert.ToString(GrdPlan[i, 6]);
                    _Qty3 = Convert.ToDouble(GrdPlan[i, 6]);

                    //if (Convert.ToDouble(_Qty2) < Convert.ToDouble(_Qty3))
                    //{

                    //}
                    //else
                    //{

                        if (_Qty1 == "")
                        {
                            _Qty4 = 0.00;
                        }
                        else
                        {
                            _Qty4 = Convert.ToDouble(_Qty1);
                        }
                        if (_Qty2 == "")
                        {
                            _Qty5 = 0.00;
                        }
                        else
                        {
                            _Qty5 = Convert.ToDouble(_Qty2);
                        }
                        if (Convert.ToDouble(_Qty4) < Convert.ToDouble(_Qty5))
                        {
                            MessageBox.Show("WoNo Qty is mismatched");
                            (GrdPlan[i, 6]) = 0.00;
                            return;
                            PanlWork.Visible = true;
                            //FlexPackingSlipNew.Visible = false;
                        }
                        else
                        {
                            _Qty3 = Convert.ToDouble(GrdPlan[i, 6]);
                            //PanlWork.Visible = false;
                            //FlexPackingSlipNew.Visible = true;
                        }
                    //}
                }
            }
        }

        private void GrdPlan_LeaveCell(object sender, EventArgs e)
        {
            Fun();
        }

        private void GrdPlan_LeaveCell_1(object sender, EventArgs e)
        {
            if (GrdPlan.ColSel == 6 || GrdPlan.ColSel == 7 || GrdPlan.ColSel == 8)
            {
                Fun();
            }
        }
    }
}
