using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class FrmBom1 : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        String Itemcode;
        double GST1=0;
        int PndFlag=1;
        int _intIncNo, _RevIncNo;
        String TmprevInc;
        private static string CostEstimationNo, RefWoNo = "";
        DataTable DtAllocate1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;
        DataTable DtAllocate2 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
           DataTable DtAllocateNew = new DataTable();
        DataTable DtDataNew = new DataTable();
        DataRow DRowNew;
        public FrmBom1()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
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

       

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "BOM":
                        if (CmbType.Text == "RM CONVERSION")
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName,customerpartno from Tbl_ItemHd where Itemcode in(select distinct ItemCode from Tbl_ItemApproval) and ItemCode not in (Select PartCode from Tbl_BOMHd) and  MainGroup='RM'", "BOM", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName,customerpartno from Tbl_ItemHd where Itemcode in(select distinct ItemCode from Tbl_ItemApproval) and ItemCode not in (Select PartCode from Tbl_BOMHd) and  MainGroup<>'RM'", "BOM", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "Group":
                            SW.SWComSearch("  select MainGroupCode,MainGroupName from Tbl_MainGroup ", "Group", "MainGroupCode", "MainGroupName", this, "", "Group Code", "Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Material":
                        SW.SWComSearch("select distinct ItemCode,ItemName,UOM,customerpartno from Tbl_ItemHd where MainGroup='" + Convert.ToString(GridBOM.CurrentRow.Cells[1].Value) + "' and ItemCode not in(select distinct ItemCode from Tbl_ItemHd where ItemCode='" + TxtItemCode.Text + "')", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "AlterGroup":
                        //SW.SWComSearch("select MainGroupCode,MainGroupName from Tbl_MainGroup where MainGroupCode='" + Convert.ToString(GridBOM.CurrentRow.Cells[0].Value) + "'", "AlterGroup", "MainGroupCode", "MainGroupName", this, "where", "Alter Group Code", "Alter Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select MainGroupCode,MainGroupName from Tbl_MainGroup ", "AlterGroup", "MainGroupCode", "MainGroupName", this, "where", "Alter Group Code", "Alter Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "AlterMaterial":
                        SW.SWComSearch(" select distinct ItemCode,ItemName,UOM,customerpartno from Tbl_ItemHd A where MainGroup='" + Convert.ToString(GrdAlterBom.CurrentRow.Cells[1].Value) + "' and a.ItemCode Not in(select distinct a.ItemCode from Tbl_ItemHd A where  a.ItemCode='" + Convert.ToString(GridBOM.CurrentRow.Cells[3].Value) + "' )", "AlterMaterial", "ItemCode", "ItemName", this, "where", "Alter Item Code", "Alter Item Name", "Desc", "UOM", "UOM", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch(" select distinct ItemCode,ItemName,UOM,customerpartno from Tbl_ItemHd A  where 1=1", "AlterMaterial", "ItemCode", "ItemName", this, "where", "Alter Item Code", "Alter Item Name", "Desc", "UOM", "UOM", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;
                    
                    case "BOMRev":
                        SW.SWComSearch("select distinct a.PartCode,b.ItemName,b.customerpartno from Tbl_BOMHd a,Tbl_ItemHd b where a.PartCode=b.ItemCode", "BOMRev", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RepeatItemCode":
                        SW.SWComSearch("select distinct a.PartCode,b.ItemName,b.customerpartno from Tbl_BOMHd a,Tbl_ItemHd b where a.PartCode=b.ItemCode", "RepeatItemCode", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "BOM":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        GridBOM.Focus();
                        break;

                    case "Group":
                        int RowCount = GridBOM.RowCount;
                        if ((GridBOM.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridBOM.RowCount;
                            GridBOM.Rows.Add();
                            GridBOM.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GridBOM.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            GridBOM.Rows[RowCount - 1].Cells[3].Value = "";
                            GridBOM.Rows[RowCount - 1].Cells[4].Value = "";
                            GridBOM.Rows[RowCount - 1].Cells[3].Selected = true;
                            GridBOM.CurrentCell = GridBOM.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            GridBOM.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GridBOM.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            GridBOM.CurrentRow.Cells[3].Value = "";
                            GridBOM.CurrentRow.Cells[4].Value = "";
                            GridBOM.CurrentRow.Cells[3].Selected = true;
                            GridBOM.CurrentCell = GridBOM.CurrentRow.Cells[3];
                        }
                        break;

                    case "AlterGroup":
                          RowCount = GrdAlterBom.RowCount;
                          if ((GrdAlterBom.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdAlterBom.RowCount;
                            GrdAlterBom.Rows.Add();
                            GrdAlterBom.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                            GrdAlterBom.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                            GrdAlterBom.Rows[RowCount - 1].Cells[3].Value = "";
                            GrdAlterBom.Rows[RowCount - 1].Cells[4].Value = "";
                            GrdAlterBom.Rows[RowCount - 1].Cells[3].Selected = true;
                            GrdAlterBom.CurrentCell = GrdAlterBom.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            GrdAlterBom.CurrentRow.Cells[1].Value = FrmView.listvar;
                            GrdAlterBom.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                            GrdAlterBom.CurrentRow.Cells[3].Value = "";
                            GrdAlterBom.CurrentRow.Cells[4].Value = "";
                            GrdAlterBom.CurrentRow.Cells[3].Selected = true;
                            GrdAlterBom.CurrentCell = GrdAlterBom.CurrentRow.Cells[3];
                        }
                        break;


                    case "Material":
                        RowCount = GridBOM.RowCount;
                        if ((GridBOM.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridBOM, FrmView.listvar, 3))
                            {
                                RowCount = GridBOM.RowCount;
                                GridBOM.Rows.Add();
                                String Itemcode = FrmView.listvar;
                                GridBOM.Rows[RowCount - 1].Cells[3].Value = FrmView.listvar;
                                GridBOM.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                                GridBOM.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar1;
                                DataTable Dt = new DataTable();
                                Dt = BL.BOMSelect(FrmView.listvar, "ItemDet", 0, "", "");
                                if (Dt.Rows.Count > 0)
                                {
                                    GridBOM.Rows[RowCount - 1].Cells[5].Value = Dt.Rows[0]["ItemShape"].ToString();
                                    GridBOM.Rows[RowCount - 1].Cells[7].Value = Dt.Rows[0]["StandardName"].ToString();
                                    GridBOM.Rows[RowCount - 1].Cells[8].Value = Dt.Rows[0]["GradeName"].ToString();
                                    GridBOM.Rows[RowCount - 1].Cells[11].Value = Dt.Rows[0]["Length"].ToString();
                                    GridBOM.Rows[RowCount - 1].Cells[12].Value = Dt.Rows[0]["Width"].ToString();
                                    GridBOM.Rows[RowCount - 1].Cells[13].Value = Dt.Rows[0]["Thicness"].ToString();
                                    GST1 = Convert.ToDouble(Dt.Rows[0]["WeightQty"].ToString());
                                    //GridBOM.Rows[RowCount - 1].Cells[15].Value = Dt.Rows[0]["WeightQty"].ToString();
                                    //txtitemweight.Text = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                    //GridBOM.CurrentRow.Cells[17].Value = Convert.ToDouble(txtitemweight.Text) - Convert.ToDouble(GridBOM.CurrentRow.Cells[16].Value);

                                }
                                GridBOM.Rows[RowCount - 1].Cells[5].Selected = true;
                                GridBOM.CurrentCell = GridBOM.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridBOM, FrmView.listvar, 3))
                            {
                                GridBOM.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GridBOM.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                                GridBOM.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                                DataTable Dt = new DataTable();
                                Dt = BL.BOMSelect(FrmView.listvar, "ItemDet", 0, "", "");
                                if (Dt.Rows.Count > 0)
                                {
                                    GridBOM.CurrentRow.Cells[5].Value = Dt.Rows[0]["ItemShape"].ToString();
                                    GridBOM.CurrentRow.Cells[7].Value = Dt.Rows[0]["StandardName"].ToString();
                                    GridBOM.CurrentRow.Cells[8].Value = Dt.Rows[0]["GradeName"].ToString();
                                    GridBOM.CurrentRow.Cells[11].Value = Dt.Rows[0]["Length"].ToString();
                                    GridBOM.CurrentRow.Cells[12].Value = Dt.Rows[0]["Width"].ToString();
                                    GridBOM.CurrentRow.Cells[13].Value = Dt.Rows[0]["Thicness"].ToString();
                                    GST1 = Convert.ToDouble(Dt.Rows[0]["WeightQty"].ToString());
                                    //GridBOM.CurrentRow.Cells[15].Value = Dt.Rows[0]["WeightQty"].ToString();
                                    //txtitemweight.Text = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                    //GridBOM.CurrentRow.Cells[17].Value = Convert.ToDouble(txtitemweight.Text) - Convert.ToDouble(GridBOM.CurrentRow.Cells[16].Value);

                                }
                                GridBOM.CurrentRow.Cells[5].Selected = true;
                                GridBOM.CurrentCell = GridBOM.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;
                    case "AlterMaterial":
                        RowCount = GrdAlterBom.RowCount;
                        if ((GrdAlterBom.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdAlterBom, FrmView.listvar, 3))
                            {
                                RowCount = GrdAlterBom.RowCount;
                                GrdAlterBom.Rows.Add();
                                GrdAlterBom.Rows[RowCount - 1].Cells[3].Value = FrmView.listvar;
                                GrdAlterBom.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                                GrdAlterBom.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar1;
                                DataTable Dt = new DataTable();
                                Dt = BL.BOMSelect(FrmView.listvar, "InnerItemDet", 0, "", "");
                                if (Dt.Rows.Count > 0)
                                {
                                    GrdAlterBom.Rows[RowCount - 1].Cells[5].Value = Dt.Rows[0]["ItemShape"].ToString();
                                    GrdAlterBom.Rows[RowCount - 1].Cells[7].Value = Dt.Rows[0]["StandardName"].ToString();
                                    GrdAlterBom.Rows[RowCount - 1].Cells[8].Value = Dt.Rows[0]["GradeName"].ToString();
                                    GrdAlterBom.Rows[RowCount - 1].Cells[11].Value = Dt.Rows[0]["Length"].ToString();
                                    GrdAlterBom.Rows[RowCount - 1].Cells[12].Value = Dt.Rows[0]["Width"].ToString();
                                    GrdAlterBom.Rows[RowCount - 1].Cells[13].Value = Dt.Rows[0]["Thicness"].ToString();
                                    GST1 = Convert.ToDouble(Dt.Rows[0]["WeightQty"].ToString());
                                    //GrdAlterBom.Rows[RowCount - 1].Cells[15].Value = Dt.Rows[0]["WeightQty"].ToString();

                                }
                                GrdAlterBom.Rows[RowCount - 1].Cells[5].Selected = true;
                                GrdAlterBom.CurrentCell = GrdAlterBom.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdAlterBom, FrmView.listvar, 3))
                            {
                                GrdAlterBom.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GrdAlterBom.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                                GrdAlterBom.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                                DataTable Dt = new DataTable();
                                Dt = BL.BOMSelect(FrmView.listvar, "InnerItemDet", 0, "", "");
                                if (Dt.Rows.Count > 0)
                                {
                                    GrdAlterBom.CurrentRow.Cells[5].Value = Dt.Rows[0]["ItemShape"].ToString();
                                    GrdAlterBom.CurrentRow.Cells[7].Value = Dt.Rows[0]["StandardName"].ToString();
                                    GrdAlterBom.CurrentRow.Cells[8].Value = Dt.Rows[0]["GradeName"].ToString();
                                    GrdAlterBom.CurrentRow.Cells[11].Value = Dt.Rows[0]["Length"].ToString();
                                    GrdAlterBom.CurrentRow.Cells[12].Value = Dt.Rows[0]["Width"].ToString();
                                    GrdAlterBom.CurrentRow.Cells[13].Value = Dt.Rows[0]["Thicness"].ToString();
                                    GST1 = Convert.ToDouble(Dt.Rows[0]["WeightQty"].ToString());
                                    //GrdAlterBom.CurrentRow.Cells[15].Value = Dt.Rows[0]["WeightQty"].ToString();
                                  //double  GST1 = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);

                                }
                                GrdAlterBom.CurrentRow.Cells[5].Selected = true;
                              //  GrdAlterBom.CurrentCell = GrdAlterBom.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;


                    case "BOMRev":
                        TxtSItemCode.Text = FrmView.listvar;
                        break;
                    case "RepeatItemCode":
                        TxtReItemcode.Text = FrmView.listvar;
                        TxtReItemName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void weightcal()
        {
            DataTable Dt = new DataTable();
            Dt = BL.BOMSelect(Convert.ToString(GridBOM.CurrentRow.Cells[3].Value), "ItemDet", 0, "", "");
            if (Dt.Rows.Count > 0)
            {
               
                GST1 = Convert.ToDouble(Dt.Rows[0]["WeightQty"].ToString());

            }
        }

        private void SubTotal()
        {
            try
            {
                Double _TotalAmt = 0;
                double dblTotal = 0, CrTotal = 0;

                Double _Amount, _GridAmount, GST, CGST, SGST, IGST, UTGST;
                _Amount = 0; _TotalAmt = 0; GST = 0;  CGST = 0; SGST = 0; IGST = 0; UTGST = 0;
                //if (GridBOM.RowCount >= 2)
                //{

                    for (int i = 0; i < GridBOM.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GridBOM.CurrentRow.Cells[6].Value) == "NOS")
                        {
                            weightcal();
                                //GridBOM.Rows[RowCount - 1].Cells[15].Value = Dt.Rows[0]["WeightQty"].ToString();
                                //txtitemweight.Text = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                //GridBOM.CurrentRow.Cells[17].Value = Convert.ToDouble(txtitemweight.Text) - Convert.ToDouble(GridBOM.CurrentRow.Cells[16].Value);

                            _GridAmount = Convert.ToDouble(GridBOM.Rows[i].Cells[14].Value);
                            _Amount = Convert.ToDouble(GridBOM.Rows[i].Cells[16].Value);

                            GridBOM.Rows[i].Cells[17].Value = (_Amount * _GridAmount);
                            GST = Convert.ToDouble(GridBOM.Rows[i].Cells[17].Value);
                            GridBOM.Rows[i].Cells[18].Value = GST1 - GST;
                        }
                        else if (Convert.ToString(GridBOM.CurrentRow.Cells[6].Value) == "KGS")
                        {
                            IGST=  Convert.ToDouble (GridBOM.Rows[i].Cells[10].Value);
                            _GridAmount = Convert.ToDouble(GridBOM.Rows[i].Cells[14].Value);
                            _Amount = Convert.ToDouble(GridBOM.Rows[i].Cells[16].Value);

                            GridBOM.Rows[i].Cells[17].Value = (_Amount * _GridAmount);
                            GST = Convert.ToDouble(GridBOM.Rows[i].Cells[17].Value);
                            GridBOM.Rows[i].Cells[19].Value = IGST - GST;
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
        

        public void DisplayHdTable(string PartCode, string FlagType, int RevisionNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMSelect(PartCode, FlagType, RevisionNo, "", "");
                if (Dt.Rows.Count > 0)
                {
                    TxtItemCode.Text = Dt.Rows[0]["PartCode"].ToString();
                    TxtItemName.Text = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text, "", "", "", "");               
                    txtCustRev.Text = RevisionNo.ToString();
                    TxtWeight.Text = Dt.Rows[0]["Weights"].ToString();
                    CmbType.Text = Dt.Rows[0]["Type"].ToString();
                    ChkRev.Visible = true;
                    TxtMasterBatch.Text = Dt.Rows[0]["MasterBatch"].ToString();
                    TxtShotWeight.Text = Dt.Rows[0]["ShotWeight"].ToString();
                    TxtBatchRatio.Text = Dt.Rows[0]["MasterBatchRatio"].ToString();
                    TxtRunner.Text = Dt.Rows[0]["RunnerWeight"].ToString();
                    TxtSingleCom.Text = Dt.Rows[0]["SingleComponentWeight"].ToString();
                 

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string PartCode, string FlagType, int RevisionNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMSelect(PartCode, "SelectDt", RevisionNo, "", "");
                if (Dt.Rows.Count > 0)
                {
                    GridBOM.Rows.Clear();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GridBOM.Rows.Add();
                        GridBOM.Rows[i].Cells[0].Value = Convert.ToString(Dt.Rows[i]["MaterialType"]);
                        GridBOM.Rows[i].Cells[1].Value = Dt.Rows[i]["CategoryCode"].ToString();
                        GridBOM.Rows[i].Cells[2].Value = Dt.Rows[i]["CategoryName"].ToString();
                        GridBOM.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialCode"].ToString();
                        GridBOM.Rows[i].Cells[4].Value = Dt.Rows[i]["MaterialName"].ToString();
                        GridBOM.Rows[i].Cells[5].Value = Dt.Rows[i]["MaterialShape"].ToString();
                        GridBOM.Rows[i].Cells[6].Value = Dt.Rows[i]["UOM"].ToString();
                        GridBOM.Rows[i].Cells[7].Value = Dt.Rows[i]["Standard"].ToString();
                        GridBOM.Rows[i].Cells[8].Value = Dt.Rows[i]["Grade"].ToString();
                        GridBOM.Rows[i].Cells[9].Value = Dt.Rows[i]["FGWeight"].ToString();
                        GridBOM.Rows[i].Cells[10].Value = Dt.Rows[i]["Quantity"].ToString();
                        GridBOM.Rows[i].Cells[11].Value = Dt.Rows[i]["Length"].ToString();
                        GridBOM.Rows[i].Cells[12].Value = Dt.Rows[i]["Width"].ToString();
                        GridBOM.Rows[i].Cells[13].Value = Dt.Rows[i]["Thickness"].ToString();
                        GridBOM.Rows[i].Cells[14].Value = Dt.Rows[i]["NCPB"].ToString();
                        GridBOM.Rows[i].Cells[15].Value = Dt.Rows[i]["SectionWeight"].ToString();
                        double a =Convert.ToDouble( Dt.Rows[i]["BlankWeight"].ToString());
                        GridBOM.Rows[i].Cells[16].Value = Convert.ToDouble(a) / Convert.ToDouble(GridBOM.Rows[i].Cells[14].Value);
                        GridBOM.Rows[i].Cells[17].Value = Dt.Rows[i]["BlankWeight"].ToString();
                        GridBOM.Rows[i].Cells[18].Value = Dt.Rows[i]["ScrapPer"].ToString();
                        ChkRev.Visible = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            try
            {
                GrdBom.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.BOMSelect("", "Fill", 0, "", "");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdBom.Rows.Add();
                        GrdBom.Rows[i].Cells[0].Value = Dt.Rows[i]["PartCode"].ToString();
                        GrdBom.Rows[i].Cells[1].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["PartCode"].ToString(), "", "", "", "");
                        GrdBom.Rows[i].Cells[3].Value = Dt.Rows[i]["RevNo"].ToString();
                        GrdBom.Rows[i].Cells[2].Value = SW.SWGetTblFld("customerpartno", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["PartCode"].ToString(), "", "", "", "");
                        GrdBom.Rows[i].Cells[4].Value = Dt.Rows[i]["BOMNo"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void FillGrid1()
        {
            try
            {
                GrdBom.Rows.Clear();
                DataTable Dt = new DataTable();
                Dt = BL.BOMSelect("", "FillShow", 0, "", "");
                if (Dt.Rows.Count > 0)
                {
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GrdBom.Rows.Add();
                        GrdBom.Rows[i].Cells[0].Value = Dt.Rows[i]["PartCode"].ToString();
                        GrdBom.Rows[i].Cells[1].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["PartCode"].ToString(), "", "", "", "");
                        GrdBom.Rows[i].Cells[3].Value = Dt.Rows[i]["RevNo"].ToString();
                        GrdBom.Rows[i].Cells[2].Value = SW.SWGetTblFld("customerpartno", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["PartCode"].ToString(), "", "", "", "");
                        GrdBom.Rows[i].Cells[4].Value = Dt.Rows[i]["BOMNo"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    

        public void ChangeRecord(String StrAction)
        {
            try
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void InsertTable(string FlagType)
        {
            DataTable dt = new DataTable();
            Blayer BL = new Blayer();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow;
            if (BtnSubmit.Text == "&Submit")
            {
                Codegen();
            }

            DtData.Columns.Add(new DataColumn("BOMNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CategoryCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CategoryName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialShape", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Standard", typeof(String)));
            DtData.Columns.Add(new DataColumn("Grade", typeof(String)));
            DtData.Columns.Add(new DataColumn("FGWeight", typeof(String)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("Length", typeof(String)));
            DtData.Columns.Add(new DataColumn("Width", typeof(String)));
            DtData.Columns.Add(new DataColumn("Thickness", typeof(String)));
            DtData.Columns.Add(new DataColumn("NCPB", typeof(String)));
            DtData.Columns.Add(new DataColumn("SectionWeight", typeof(String)));
            DtData.Columns.Add(new DataColumn("BlankWeight", typeof(String)));
            DtData.Columns.Add(new DataColumn("ScrapPer", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("MaterialType", typeof(String)));


            DtData.Rows.Clear();
            for (int i = 0; i < GridBOM.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["BOMNo"] = TxtBomNo.Text;
                DRow["PartCode"] = TxtItemCode.Text;
                DRow["MaterialType"] = Convert.ToString(GridBOM.Rows[i].Cells[0].Value);
                DRow["CategoryCode"] = Convert.ToString(GridBOM.Rows[i].Cells[1].Value);
                DRow["CategoryName"] = Convert.ToString(GridBOM.Rows[i].Cells[2].Value);
                DRow["MaterialCode"] = Convert.ToString(GridBOM.Rows[i].Cells[3].Value);
                DRow["MaterialName"] = Convert.ToString(GridBOM.Rows[i].Cells[4].Value);
                DRow["MaterialShape"] = Convert.ToString(GridBOM.Rows[i].Cells[5].Value);
                DRow["UOM"] = Convert.ToString(GridBOM.Rows[i].Cells[6].Value);
                DRow["Standard"] = Convert.ToString(GridBOM.Rows[i].Cells[7].Value);
                DRow["Grade"] = Convert.ToString(GridBOM.Rows[i].Cells[8].Value);
                DRow["FGWeight"] = Convert.ToString(GridBOM.Rows[i].Cells[9].Value);
                DRow["Quantity"] = Convert.ToString(GridBOM.Rows[i].Cells[10].Value);
                DRow["Length"] = Convert.ToString(GridBOM.Rows[i].Cells[11].Value);
                DRow["Width"] = Convert.ToString(GridBOM.Rows[i].Cells[12].Value);
                DRow["Thickness"] = Convert.ToString(GridBOM.Rows[i].Cells[13].Value);
                DRow["NCPB"] = Convert.ToString(GridBOM.Rows[i].Cells[14].Value);
                DRow["SectionWeight"] = Convert.ToString(GridBOM.Rows[i].Cells[15].Value);
                DRow["BlankWeight"] = Convert.ToString(GridBOM.Rows[i].Cells[17].Value);
                DRow["ScrapPer"] = Convert.ToString(GridBOM.Rows[i].Cells[18].Value);
                DRow["SINO"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
                DtAllocate2 = DtData2;
            }


            if (dt.Rows.Count == 0)
            {
                string Srevflag = "";
                if (ChkRev.Checked == true)
                {
                    Srevflag = "1";
                }
                else
                {
                    Srevflag = "0";
                }

                DtAllocate2 = DtData2;
                DtAllocateNew = DtDataNew;
                dt = BL.BOMinsert1(TxtItemCode.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Srevflag,
                txtCustRev.Text, txtRevDt.Text, TxtRevReason.Text, TxtIssueNo.Text, TxtIssueDate.Text, FlagType, DtAllocate, TxtBomNo.Text,
                TxtincNo.Text, TxtWeight.Text, DtAllocate2, CmbType.Text, TxtMasterBatch.Text, TxtBatchRatio.Text, TxtShotWeight.Text, TxtRunner.Text, TxtSingleCom.Text, DtAllocateNew);

                ErrorResult = BL.checkErrorinDatatable(dt);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    GridBOM.Rows.Clear();
                    GrdAlterBom.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    
                    if (MdlAuto.ModuleName == "Production")
                    {
                        SW.SetFunctionalrights("Production", "BOM");
                    }
                    else if (MdlAuto.ModuleName == "R & D")
                    {
                        SW.SetFunctionalrights("R & D", "BOM");
                    }
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    ChkRev.Visible = false;
                    LblIssueNo.Visible = false;
                    TxtIssueNo.Visible = false;
                    LblIssueDate.Visible = false;
                    TxtIssueDate.Visible = false;
                    DTP2.Visible = false;
                    lbldate.Visible = false;
                    TxtItemCode.Focus();
                    FillGrid();
                    Codegen();
                    ChkRepeat.Checked = false;
                    
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
        }
        public void DisplayInnerAlernateMaterial(string PartCode, string Type, int RevNo)
        {
            try
            {
                DtData2 = new DataTable();
                DtData2 = BL.BOMSelect(PartCode, Type, RevNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtNewTable(string PartCode, string Type, int RevNo)
        {
            try
            {
                DtDataNew = new DataTable();
                DtDataNew = BL.BOMSelect(PartCode, Type, RevNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdBom_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdBom.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdBom.CurrentCell.ColumnIndex == 5)
                    {
                        if (MdlAuto.ModuleName == "Production")
                        {
                            SW.SetFunctionalrights("Production", "BOM");
                        }
                        else if (MdlAuto.ModuleName == "R & D")
                        {
                            SW.SetFunctionalrights("R & D", "BOM");
                        }
                                               StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtItemCode.Text = Convert.ToString(GrdBom.CurrentRow.Cells[0].Value);
                        TxtItemName.Text = Convert.ToString(GrdBom.CurrentRow.Cells[1].Value);
                        TxtBomNo.Text = Convert.ToString(GrdBom.CurrentRow.Cells[4].Value);
                        if (TxtBomNo.Text != "")
                        {
                            int incNo = Convert.ToInt16(TxtBomNo.Text.Substring(2, TxtBomNo.Text.Length - 2));

                            TxtincNo.Text = Convert.ToString(incNo);
                        }
                        DisplayInnerAlernateMaterial(TxtItemCode.Text, "SelectAlternateMaterial", Convert.ToInt32(GrdBom.CurrentRow.Cells[3].Value));
                        DisplayHdTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectHd", Convert.ToInt16(GrdBom.CurrentRow.Cells[3].Value));
                        DisplayDtTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectDt", Convert.ToInt16(GrdBom.CurrentRow.Cells[3].Value));
                        DisplayDtNewTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectInnerDt", Convert.ToInt16(GrdBom.CurrentRow.Cells[3].Value));
                        //DisplayDtRevTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectRev");
                        GrdBom.Visible = true;
                     
                        TbCtrlBom.SelectedTab = Add;
                        TxtItemCode.Focus();
                        ChkRev.Visible = true;
                        BtnSubmit.Visible = true;
                        ChkRev.Enabled = true;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdBom.CurrentCell.ColumnIndex == 6)
                    {
                        if (SW.ChkReverseData("This Item Code", "Tbl_BOMApproval", "ItemCode", Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "", "", "BOM Approval"))
                        {
                            if (SWOT_MFG.MdlAuto.StrUserName.ToUpper()!="")
                            {
                                if (MdlAuto.ModuleName == "Production")
                                {
                                    SW.SetFunctionalrights("Production", "BOM");
                                }
                                else if (MdlAuto.ModuleName == "R & D")
                                {
                                    SW.SetFunctionalrights("R & D", "BOM");
                                }
                               
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.BOMSelect(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "Delete", Convert.ToInt16(GrdBom.CurrentRow.Cells[3].Value), "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtSItemCode.Clear();
                                        FillGrid();
                                        Codegen();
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void txtPartToolCde_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BOM");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartToolCde_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("BOM");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartToolCde_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    {
                        SW.VisibleF1Hlp(lbls, lblF1, 0);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartToolCde_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_TChkMapHd", "ToolCode", TxtItemCode.Text) == false)
                    {
                        TxtItemCode.Text = "";
                        TxtItemCode.Focus();
                    }
                    lblF1.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtPartToolCde_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("BOM");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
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

        private void txtPartToolNme_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtTypeCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtTypeName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCustRev_KeyPress(object sender, KeyPressEventArgs e)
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

        private void txtCustRev_KeyDown(object sender, KeyEventArgs e)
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

        private void txtRevDt_Enter(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtRevDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (txtRevDt.Text.Length < 10)
                {
                    SW.IsDate(txtRevDt.Text);
                    txtRevDt.Clear();
                    txtRevDt.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffDate_Enter(object sender, EventArgs e)
        {
            try
            {
               
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEffDate_Leave(object sender, EventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtRevDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

      
        private void txtPartToolNme_KeyDown(object sender, KeyEventArgs e)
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

        private void txtTypeCode_KeyDown(object sender, KeyEventArgs e)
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

        private void txtTypeName_KeyDown(object sender, KeyEventArgs e)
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


        private void BtnCancel_Click(object sender, EventArgs e)
        {

            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "BOM");
                }
                else if (MdlAuto.ModuleName == "R & D")
                {
                    SW.SetFunctionalrights("R & D", "BOM");
                }
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);

                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                  
                  
                    groupBox1.Visible = true;
                  
                    groupBox3.Visible = true;
                    lblF1.Visible = false;
                    lblHelp.Visible = false;
                    LblRowDel.Visible = false;
                    lbldate.Visible = false;
                    ChkRepeat.Checked = false;
                   
                   
                    if (ChkRev.Checked == true)
                    {
                        LblRevNo.Visible = true;
                        LblRevDate.Visible = true;
                        txtCustRev.Visible = true;
                        txtRevDt.Visible = true;
                        DTP1.Visible = true;
                        DTP2.Visible = true;
                        LblIssueNo.Visible = true;
                        TxtIssueNo.Visible = true;
                        LblIssueDate.Visible = true;
                        TxtIssueDate.Visible = true;
                        lbldate.Visible = true;
                    }
                    Codegen();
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

       
        private void GridBOM_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridBOM);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    
                }
                else
                {
                    StrAction = "Update";
                   
                    if (SW.ChkReverseData("This Item ", "Tbl_BomApproval", "ItemCode", TxtItemCode.Text, "RevNo", txtCustRev.Text, "Bom Approval") == false)
                    {
                        return;
                    }
                    if (PndFlag == 0)
                    {
                        MessageBox.Show("Close Pending JobCard ", SW.strCompanyName);
                        return;                    
                    }
                }

                if (ChkRev.Checked == true && TxtRevReason.Text == "")
                {
                    MessageBox.Show("Revision Reason Should Be Must", SW.strCompanyName);
                    TxtRevReason.Focus();
                    return;
                }

                if (TxtItemCode.Text == "")
                {
                    MessageBox.Show("Part No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtItemCode.Focus();
                }

                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.ValidateForm(this))
                        {
                            if (SW.SWGridValidate(GridBOM))
                            {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btCancel_Click(object sender, EventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "BOM");
                }
                else if (MdlAuto.ModuleName == "R & D")
                {
                    SW.SetFunctionalrights("R & D", "BOM");
                }
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                 
                    GridBOM.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CmbType.SelectedIndex = 0;
                    TxtItemCode.Focus();
                    ChkRev.Visible = false;
                    ChkRev.Enabled = false;
                 
                }
                Codegen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSItemCode.Clear();
                FillGrid1();
                TxtSItemCode.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

         
        private void TxtSPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BOMRev");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                FrmV.Show(this);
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
                SW.VisibleF1Hlp(lbls, lblF1, 0);
                labhelp.Visible = true;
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("BOMRev");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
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
                Callsearch("BOMRev");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                FrmV.Show(this);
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
                labhelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSPartNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSItemCode.Text != "")
                {
                    GrdBom.Rows.Clear();
                    DataTable Dt = new DataTable();
                    Dt = BL.BOMSelect(FrmView.listvar, "SelectHd", 0, "", "");
                    if (Dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < Dt.Rows.Count; i++)
                        {
                            GrdBom.Rows.Add();
                            GrdBom.Rows[i].Cells[0].Value = Dt.Rows[i]["PartCode"].ToString();
                            GrdBom.Rows[i].Cells[1].Value = Dt.Rows[i]["PartName"].ToString();
                            GrdBom.Rows[i].Cells[2].Value = Dt.Rows[i]["RevNo"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBom_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBom);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBom_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdBom);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TbCtrlBom_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlBom.SelectedTab.Text == "Edit")
                {

                    GridBOM.Visible = true;
                    GridBOM.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    groupBox3.Visible = true;
                    GrpBomDetails.Visible = true;
                    CmbType.SelectedIndex = 0;
                   // GrdBom.VirtualMode = true;
                    Codegen();
                    
                }
                else if (TbCtrlBom.SelectedTab.Text == "Cancel")
                {
                  
                    GridBOM.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    CmbType.SelectedIndex = 0;
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    Codegen();
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbType.Text != "")
                    {
                        Callsearch("BOM");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("CHOOSE THE TYPE");
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            lblF1.Visible = true;
        }

        private void TxtItemCode_Leave(object sender, EventArgs e)
        {
            lblF1.Visible = false;
        }

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("BOM");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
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

        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("BOM");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridBOM, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GridBOM.CurrentCell.ColumnIndex == 0)
                    {
                        if (TxtItemCode.Text != "")
                        {
                            Callsearch("Group");
                              SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Part No Should not be empty");
                        }
                    }
                    if (GridBOM.CurrentCell.ColumnIndex == 2)
                    {
                        if (TxtItemCode.Text != "")
                        {
                            Callsearch("Material");
                              SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Part No Should not be empty");
                        }
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    string MatCode=GridBOM.Rows[GridBOM.CurrentRow.Index].Cells[1].ToString();
                    SW.STRowDelete(GridBOM);
                    InnerDataDelF2Bom(DtData2, MatCode, "");
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridBOM.Rows.Insert(GridBOM.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridBOM);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {

            try
            {
                SW.SWRowHeaderNo(GridBOM);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_CellEnter_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridBOM.CurrentCell.ColumnIndex == 1 || GridBOM.CurrentCell.ColumnIndex == 3)
                {
                    lblHelp.Visible = true;
                }
                LblInsRow.Visible = true;
                LblDelRow.Visible = true;
                if (GridBOM.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_CellLeave_1(object sender, DataGridViewCellEventArgs e)
        
{
            try
            {
                if (GridBOM.CurrentCell.ColumnIndex == 1 || GridBOM.CurrentCell.ColumnIndex == 2)
                {
                    lblHelp.Visible = false;
                }
                LblInsRow.Visible = true;
                if (GridBOM.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }

                if (Convert.ToDouble(GridBOM.Rows[0].Cells[16].Value)>0)
                {
                    SubTotal();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

   

        private void DTP1_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                txtRevDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridBOM.CurrentCell.ColumnIndex == 1)
                {
                    if (TxtItemCode.Text != "")
                    {
                        Callsearch("Group");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Part No Should not be empty");
                    }
                }

                else if (GridBOM.CurrentCell.ColumnIndex == 3)
                {
                    if (TxtItemCode.Text != "")
                    {
                        Callsearch("Material");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Part No Should not be empty");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GridBOM.CurrentCell.ColumnIndex == 1)
                    {
                       
                            Callsearch("Group");
                              SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                            FrmV.Show(this);
                        
                    }
                   
                    if (GridBOM.CurrentCell.ColumnIndex == 3)
                    {
                          Callsearch("Material");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                          FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdBom.Rows.Clear();
                if (TxtSItemCode.Text != "")
                {
                    DataTable Dt = new DataTable();
                    Dt = BL.BOMSelect(TxtSItemCode.Text, "SelectHd", 0, "", "");
                    int row = Dt.Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdBom.Rows.Add();
                            GrdBom.Rows[i].Cells[0].Value = Dt.Rows[i]["PartCode"].ToString();
                            GrdBom.Rows[i].Cells[1].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["PartCode"].ToString(), "", "", "", "");
                            GrdBom.Rows[i].Cells[3].Value = Dt.Rows[i]["RevNo"].ToString();
                            GrdBom.Rows[i].Cells[2].Value = SW.SWGetTblFld("customerpartno", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["PartCode"].ToString(), "", "", "", "");
                            GrdBom.Rows[i].Cells[4].Value = Dt.Rows[i]["BOMNo"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BOMRev");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("BOMRev");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("BOMRev");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_Enter(object sender, EventArgs e)
        {
            labhelp.Visible = true;
        }

        private void TxtSItemCode_Leave(object sender, EventArgs e)
        {
            labhelp.Visible = false;
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {

        
            GrpBomDetails.Visible = true;
            PndFlag = 1;
        }

        private void GridBOM_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridBOM);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void TxtIssueDate_Enter(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtIssueDate.Text != "")
                {
                    if (TxtIssueDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtIssueDate.Text);
                        TxtIssueDate.Clear();
                        TxtIssueDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtIssueDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBom_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "BOM");
                }
                else if (MdlAuto.ModuleName == "R & D")
                {
                    SW.SetFunctionalrights("R & D", "BOM");
                }
                e.Cancel = true;
                BtnCancel_Click("Cancel", e);
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBom_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GridBOM);
                SW.SWRowHeaderNo(GridBOM);
                SW.SWGridColor(GrdBom);
                SW.SWRowHeaderNo(GrdBom);
                SW.SWGridColor(GrdAlterBom);
                SW.SWRowHeaderNo(GrdAlterBom);
                SW.SWGridColor(GrdAlterBom);
                SW.SWRowHeaderNo(GrdAlterBom);

                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "BOM");
                }
                else if (MdlAuto.ModuleName == "R & D")
                {
                    SW.SetFunctionalrights("R & D", "BOM");
                }
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                CmbType.Focus();
                labhelp.Visible = false;
                CmbType.SelectedIndex = 0;
                lblRevReason.Visible = false;
                TxtRevReason.Visible = false;
               
                DtData2.Columns.Add(new DataColumn("BomNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("PartCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("MQuantity", typeof(String)));
                DtData2.Columns.Add(new DataColumn("CategoryCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("CategoryName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("AlterMaterialCode", typeof(String)));
                DtData2.Columns.Add(new DataColumn("AlterMaterialName", typeof(String)));
                DtData2.Columns.Add(new DataColumn("MaterialShape", typeof(String)));
                DtData2.Columns.Add(new DataColumn("UOM", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Standard", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Grade", typeof(String)));
                DtData2.Columns.Add(new DataColumn("FGWeight", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Quantity", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Length", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Width", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Thickness", typeof(String)));
                DtData2.Columns.Add(new DataColumn("NCPB", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SectionWeight", typeof(String)));
                DtData2.Columns.Add(new DataColumn("BlankWeight", typeof(String)));
                DtData2.Columns.Add(new DataColumn("ScrapPer", typeof(String)));
                DtData2.Columns.Add(new DataColumn("MasterBatchreq", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("MSINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("MaterialType", typeof(String)));

          
                DtDataNew.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
                DtDataNew.Columns.Add(new DataColumn("MaterialName", typeof(String)));
                DtDataNew.Columns.Add(new DataColumn("MQuantity", typeof(String)));
                DtDataNew.Columns.Add(new DataColumn("AlterMaterialCode", typeof(String)));
                DtDataNew.Columns.Add(new DataColumn("AlterMaterialName", typeof(String)));
                DtDataNew.Columns.Add(new DataColumn("Selected", typeof(String)));
                DtDataNew.Columns.Add(new DataColumn("SINO", typeof(int)));


                Codegen();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBom_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPayroll", "Parent", "Department", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmBom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtIssueNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtIssueNo.Text, e);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtIssueDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                DataTable dtH = new DataTable();
                dtH = BL.BOMSelect(TxtItemCode.Text, "ApprovalPending", 0, "", "");
                if (dtH.Rows.Count > 0 && ChkRev.Checked == true)
                {
                    if (Convert.ToString(dtH.Rows[0]["ItemCount"]) == "1")
                    {
                        MessageBox.Show("This Item Approval Pending", SW.strCompanyName);
                        ChkRev.Checked = false;
                        return;
                    }
                }
                if (ChkRev.Checked == true)
                {
                    LblIssueNo.Visible = true;
                    TxtIssueNo.Visible = true;
                    LblIssueDate.Visible = true;
                    TxtIssueDate.Visible = true;
                    DTP2.Visible = true;
                    lbldate.Visible = true;
                    LblRevNo.Visible = true;
                    txtCustRev.Visible = true;
                    LblRevDate.Visible = true;
                    txtRevDt.Visible = true;
                    TxtRevReason.Visible = true;
                    lblRevReason.Visible = true;
                    
                    DTP1.Visible = true;
                    txtRevDt.Visible = true;
                    int count = 0;

                    SqlConnection con;
                    con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' From Tbl_BOMRev Where PartCode='" + TxtItemCode.Text + "'", con);
                    SqlDataReader dr;
                    dr = cmd.ExecuteReader();

                    while (dr.Read())
                    {
                        if (dr["RevNo"] == DBNull.Value)
                        {
                            count = 1;
                        }
                        else
                        {
                            count = Convert.ToInt32(dr["RevNo"].ToString());
                            count += 1;
                        }
                    }
                    txtCustRev.Text = count.ToString();
                    dr.Close();
                    con.Close();
                    txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                   
                }
                else
                {
                    LblRevNo.Visible = false;
                    txtCustRev.Visible = false;
                    LblRevDate.Visible = false;
                    txtRevDt.Visible = false;
                    DTP1.Visible = false;
                    txtRevDt.Visible = false;
                    TxtRevReason.Visible = false;
                    lblRevReason.Visible = false;
                    
                    int count = 0;
                    SqlConnection con;
                    con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Select  MAX(CONVERT(numeric(18,0),RevNo))  as 'RevNo' From Tbl_BOMRev Where PartCode='" + TxtItemCode.Text + "'", con);
                    SqlDataReader dr;
                    dr = cmd.ExecuteReader();

                    while (dr.Read())
                    {
                        if (dr["RevNo"] == DBNull.Value)
                        {
                            count = 1;
                        }
                        else
                        {
                            count = Convert.ToInt32(dr["RevNo"].ToString());
                        }
                    }
                    txtCustRev.Text = count.ToString();
                    dr.Close();
                    con.Close();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void Codegen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                DataTable dt = new DataTable();
                dt = BL.BOMSelect("", "MaxIncNo", 0, "", "");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
                    {
                        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                        TxtincNo.Text = Convert.ToString(incno + 1);
                        TxtBomNo.Text = "BO" + "0001";
                    }
                    else
                    {
                        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                        TxtincNo.Text = Convert.ToString(incno + 1);
                        TxtBomNo.Text = "BO" + Convert.ToString(String.Format("{0:D4}", incno + 1));
                    }
                }
            }
        }

        private void TxtWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtWeight.Text, e);
        }

        private void TxtReItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("RepeatItemCode");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RepeatItemCode");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RepeatItemCode");
                  SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMSelect(TxtReItemcode.Text, "Process", 0, "", "");
                if (Dt.Rows.Count > 0)
                {
                    GridBOM.Rows.Clear();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GridBOM.Rows.Add();
                        GridBOM.Rows[i].Cells[0].Value = Dt.Rows[i]["MaterialType"].ToString();
                        GridBOM.Rows[i].Cells[1].Value = Dt.Rows[i]["CategoryCode"].ToString();
                        GridBOM.Rows[i].Cells[2].Value = Dt.Rows[i]["CategoryName"].ToString();
                        GridBOM.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialCode"].ToString();
                        GridBOM.Rows[i].Cells[4].Value = Dt.Rows[i]["MaterialName"].ToString();
                        GridBOM.Rows[i].Cells[5].Value = Dt.Rows[i]["MaterialShape"].ToString();
                        GridBOM.Rows[i].Cells[6].Value = Dt.Rows[i]["UOM"].ToString();
                        GridBOM.Rows[i].Cells[7].Value = Dt.Rows[i]["Standard"].ToString();
                        GridBOM.Rows[i].Cells[8].Value = Dt.Rows[i]["Grade"].ToString();
                        GridBOM.Rows[i].Cells[9].Value = Dt.Rows[i]["FGWeight"].ToString();
                        GridBOM.Rows[i].Cells[10].Value = Dt.Rows[i]["Quantity"].ToString();
                        GridBOM.Rows[i].Cells[11].Value = Dt.Rows[i]["Length"].ToString();
                        GridBOM.Rows[i].Cells[12].Value = Dt.Rows[i]["Width"].ToString();
                        GridBOM.Rows[i].Cells[13].Value = Dt.Rows[i]["Thickness"].ToString();
                        GridBOM.Rows[i].Cells[14].Value = Dt.Rows[i]["NCPB"].ToString();
                        GridBOM.Rows[i].Cells[15].Value = Dt.Rows[i]["SectionWeight"].ToString();
                        GridBOM.Rows[i].Cells[16].Value = Dt.Rows[i]["BlankWeight"].ToString();
                        GridBOM.Rows[i].Cells[17].Value = Dt.Rows[i]["ScrapPer"].ToString();
                       
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkRepeat_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRepeat.Checked == true)
            {
                LblReitem.Visible = true;
                TxtReItemName.Visible = true;
                BtnProcess.Visible = true;
            }
            else
            {
                LblReitem.Visible = false;
                TxtReItemName.Visible = false;
                BtnProcess.Visible = false;
            }
        }

      
        private void GrdAlterBom_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
              
                if (GrdAlterBom.CurrentCell.ColumnIndex == 1)
                {

                    Callsearch("AlterGroup");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                }
                else if (GrdAlterBom.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("AlterMaterial");
                      SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAlterBom_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdAlterBom, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdAlterBom.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("AlterGroup");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    if (GrdAlterBom.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("AlterMaterial");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdAlterBom);
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdAlterBom.Rows.Insert(GrdAlterBom.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdAlterBom);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAlterBom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdAlterBom.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("AlterGroup");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                    if (GrdAlterBom.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("AlterMaterial");
                          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM1");
                        FrmV.Show(this);
                    }
                }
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
                string VntGrnNo;
                VntGrnNo = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string CategoryCode = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                        string ItemCode = TxtItemCode.Text;

                        if ((DtData2.Rows[j - 1]["MaterialCode"].ToString() == VntGrnNo && DtData2.Rows[j - 1]["PartCode"].ToString() == TxtItemCode.Text))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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
        private void InnerDataDelNew(DataTable DT1)
        {
            try
            {
                string VntGrnNo;
                VntGrnNo = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string CategoryCode = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                        string ItemCode = TxtItemCode.Text;

                        //if ((DtData2.Rows[j - 1]["MaterialCode"].ToString() == VntGrnNo && DtData2.Rows[j - 1]["PartCode"].ToString() == TxtItemCode.Text))
                        //{
                        DtDataNew.Rows.Remove(DtDataNew.Rows[j - 1]);
                        //}
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF2Bom(DataTable DT1, String CategoryCode, String ItemCode)
        {
            try
            {
                string VntGrnNo = Convert.ToString(TxtItemCode.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["MaterialCode"].ToString() == CategoryCode) && (DtData2.Rows[j - 1]["PartCode"].ToString() ==TxtItemCode.Text))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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
        public void DataTable_Read2()
        {
            try
            {
                InnerDataDel(DtData2);
                for (int i = 0; i < GrdAlterBom.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["PartCode"] = TxtItemCode.Text;
                    DRow2["BomNo"] = TxtBomNo.Text;
                    DRow2["MaterialType"] = Convert.ToString(GrdAlterBom.CurrentRow.Cells[0].Value);
                    DRow2["MaterialCode"] = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                    DRow2["CategoryCode"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[1].Value);
                    DRow2["CategoryName"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[2].Value);
                    DRow2["AlterMaterialCode"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[3].Value);
                    DRow2["AlterMaterialName"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[4].Value);
                    DRow2["MaterialShape"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[5].Value);
                    DRow2["UOM"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[6].Value);
                    DRow2["Standard"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[7].Value);
                    DRow2["Grade"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[8].Value);
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[9].Value) != "")
                    {
                        DRow2["FGWeight"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[9].Value);
                    }
                    else
                    {
                        DRow2["FGWeight"] = 0;
                    }
                   
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[10].Value) != "")
                    {
                        DRow2["Quantity"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[10].Value);
                    }
                    else
                    {
                        DRow2["Quantity"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[11].Value) != "")
                    {
                        DRow2["Length"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[11].Value);
                    }
                    else
                    {
                        DRow2["Length"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[12].Value) != "")
                    {
                        DRow2["Width"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[12].Value);
                    }
                    else
                    {
                        DRow2["Width"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[13].Value) != "")
                    {
                        DRow2["Thickness"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[13].Value);
                    }
                    else
                    {
                        DRow2["Thickness"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[14].Value) != "")
                    {
                        DRow2["NCPB"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[14].Value);
                    }
                    else
                    {
                        DRow2["NCPB"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[15].Value) != "")
                    {
                        DRow2["SectionWeight"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[15].Value);
                    }
                    else
                    {
                        DRow2["SectionWeight"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[16].Value) != "")
                    {
                        DRow2["BlankWeight"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[16].Value);
                    }
                    else
                    {
                        DRow2["BlankWeight"] = 0;
                    }
                    if (Convert.ToString(GrdAlterBom.Rows[i].Cells[17].Value) != "")
                    {
                        DRow2["ScrapPer"] = Convert.ToString(GrdAlterBom.Rows[i].Cells[17].Value);
                    }
                    else
                    {
                        DRow2["ScrapPer"] = 0;
                    }
                    DRow2["SINO"] = Convert.ToInt16(i + 1);
                    DRow2["MQuantity"] = Convert.ToString(GridBOM.CurrentRow.Cells[10].Value);
                    DRow2["MSINO"] = GridBOM.CurrentRow.Index+1;
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
                //GrdAlterBom.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DataTable_Read3()
        {
            try
            {
                InnerDataDelNew(DtDataNew);
             
                for (int i = 0; i < GrdAlternateApplicable.RowCount - 1; i++)
                {
                    if (Convert.ToInt32(GrdAlternateApplicable.Rows[i].Cells[5].Value)==1)
                    {
                        DRowNew = DtDataNew.NewRow();
                        DRowNew["MaterialCode"] = Convert.ToString(GrdAlternateApplicable.CurrentRow.Cells[0].Value);
                        DRowNew["MaterialName"] = Convert.ToString(GrdAlternateApplicable.Rows[i].Cells[1].Value);
                        DRowNew["MQuantity"] = Convert.ToString(GrdAlternateApplicable.Rows[i].Cells[2].Value);
                        DRowNew["AlterMaterialCode"] = Convert.ToString(GrdAlternateApplicable.Rows[i].Cells[3].Value);
                        DRowNew["AlterMaterialName"] = Convert.ToString(GrdAlternateApplicable.Rows[i].Cells[4].Value);
                        DRowNew["Selected"] = Convert.ToInt32(GrdAlternateApplicable.Rows[i].Cells[5].Value);
                        DRowNew["SINO"] = Convert.ToInt16(i + 1);

                        DtDataNew.Rows.Add(DRowNew);
                        DtAllocateNew = DtDataNew;
                    }
                }
                //GrdAlterBom.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnAlterOK_Click(object sender, EventArgs e)
        {

            try
            {
                if (SW.SWGridValidate(GrdAlterBom))
                {
                    DataTable_Read2();

                    GrpAlterBom.Visible = false;
                    GrpBomDetails.Visible = true;
                    GrdAlterBom.Visible = false;
                    //GrdBom.VirtualMode = true;

                    GrpBomDetails.Visible = true;
                    GridBOM.Visible = true;
                    
                    
                    groupBox3.Visible = true;
                    groupBox1.Visible = true;
                   

                    if (StrAction == "Update")
                    {
                        ChkRev.Visible = true;
                        if (ChkRev.Checked == true)
                        {
                            LblRevNo.Visible = true;
                            LblRevDate.Visible = true;
                            lblRevReason.Visible = true;

                        }
                        else
                        {
                            LblRevNo.Visible = false;
                            LblRevDate.Visible = false;
                            lblRevReason.Visible = false;
                        }
                    }
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }


        # region oldcode
        //private void InnerDataDel(DataTable DT1,string PartCode,string Matcode)
        //{
        //    try
        //    {
        //        string VntGrnNo;
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                //if ((DtData2.Rows[j - 1]["PartCode"].ToString() == VntGrnNo & DtData2.Rows[j - 1]["].ToString() == OpCode & DtData2.Rows[j - 1][2].ToString() == RetItmCode))
        //                //{
        //                //    DtData2.Rows.Remove(DtData2.Rows[j - 1]);
        //                //}
        //                //j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
# endregion

        private void BtnAlterCancel_Click(object sender, EventArgs e)
        {

            GrpAlterBom.Visible = false;
            GrpBomDetails.Visible = true;
            GrdAlterBom.Visible = false;
            GridBOM.Visible = true;
         //   GrdBom.VirtualMode = true;
            groupBox3.Visible = true;
        }

  
        private void GridBOM_CellContentClick(object sender, DataGridViewCellEventArgs e)
       {
            if (GridBOM.CurrentCell.ColumnIndex == 19)
            {
                string CategoryCode = Convert.ToString(GridBOM.CurrentRow.Cells[1].Value);
                string ItemCode = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                String BomCode=SW.SWGet_Name("PartCode","Tbl_Bomhd","PartCode",ItemCode);
                if (string.IsNullOrEmpty(BomCode) && Convert.ToDouble(GridBOM.CurrentRow.Cells[10].Value) >0)
                {
                
                if (CategoryCode != "" & ItemCode != "")
                {
                    GrpBomDetails.Visible = false;
                    GridBOM.Visible = false;
                    GrpAlterBom.Visible = true;
                    GrdAlterBom.Visible = true;
                    GrpAlterBom.BringToFront();
                   // GrdBom.VirtualMode = true;
                    groupBox3.Visible = false;
                    TxtBomNo.Text = TxtBomNo.Text;
                    if (DtData2.Rows.Count >= 1)
                    {
                        FillInnerGridAlternateMat(DtData2, "DtData2");
                    }
                }

                }


            }
            if (GridBOM.CurrentCell.ColumnIndex == 20)
            {
                //string CategoryCode = Convert.ToString(GridBOM.CurrentRow.Cells[0].Value);
                string ItemCode = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                string ItemName = Convert.ToString(GridBOM.CurrentRow.Cells[4].Value);
                TxtMainitemcode.Text = ItemCode;
                //String BomCode = SW.SWGet_Name("PartCode", "Tbl_Bomhd", "PartCode", ItemCode);
                //if (string.IsNullOrEmpty(BomCode) && Convert.ToDouble(GridBOM.CurrentRow.Cells[9].Value) > 0)
                //{

                //    if (CategoryCode != "" & ItemCode != "")
                //    {

                PnlAlterapp.Visible = true;
                PnlAlterapp.BringToFront();
                GrdAlternateApplicable.Visible = true;
                        //GrpBomDetails.Visible = false;
                        //GridBOM.Visible = false;
                        //GrpAlterBom.Visible = false;
                        ////GrdAlterBom.Visible = true;
                        //GrpAlterBom.Visible = false;
                        //// GrdBom.VirtualMode = true;
                        //groupBox3.Visible = false;
                        GrdAlternateApplicable.Rows.Clear();
                        int RowCountNew = GridBOM.CurrentCell.RowIndex + 1;
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (DtData2.Rows.Count > 0)
                            {
                                var Results = from row in DtData2.AsEnumerable()
                                              where ((row.Field<int>("MSINO") < RowCountNew))
                                              select row;
                                DataTable Found = new DataTable();
                                if (Results.Any())
                                {
                                    Found = Results.CopyToDataTable();
                                }
                                for (int j = 0; j < Found.Rows.Count; j++)
                                {
                                    GrdAlternateApplicable.Rows.Add();
                                    GrdAlternateApplicable.Rows[j].Cells[0].Value = Convert.ToString(GridBOM.CurrentRow.Cells[3].Value);
                                    GrdAlternateApplicable.Rows[j].Cells[1].Value = Convert.ToString(GridBOM.CurrentRow.Cells[4].Value);
                                    GrdAlternateApplicable.Rows[j].Cells[2].Value = Convert.ToString(GridBOM.CurrentRow.Cells[10].Value);
                                    GrdAlternateApplicable.Rows[j].Cells[3].Value = Found.Rows[j]["AlterMaterialCode"].ToString();
                                    GrdAlternateApplicable.Rows[j].Cells[4].Value = Found.Rows[j]["AlterMaterialName"].ToString();
                                }
                            }

                        }
                        else
                        {
                            if (DtDataNew.Rows.Count >= 1)
                            {
                                FillInnerGridAlternateMatNew(DtDataNew, "DtDatanew");
                            }
                        }
                //    }

                //}


            }
        }
        private void FillInnerGridAlternateMatNew(DataTable DataTab, String st)
        {
            try
            {
                //if (!string.IsNullOrEmpty(Convert.ToString(GridBOM.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridBOM.CurrentRow.Cells[2].Value)))
                //{
                String str = null;
                str = DataTab.ToString();

                if (st == "DtDatanew")
                {
                    GrdAlternateApplicable.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {

                        //if ((DtDataNew.Rows[inti]["PartCode"].ToString() == TxtItemCode.Text && (DtDataNew.Rows[inti]["MaterialCode"].ToString() == GridBOM.CurrentRow.Cells[2].Value.ToString())))
                        //{
                        GrdAlternateApplicable.Rows.Add();
                        GrdAlternateApplicable.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                        GrdAlternateApplicable.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["MaterialName"].ToString();
                        GrdAlternateApplicable.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["MQuantity"].ToString();
                        GrdAlternateApplicable.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["AlterMaterialCode"].ToString();
                        GrdAlternateApplicable.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["AlterMaterialName"].ToString();

                        if (Convert.ToString(DataTab.Rows[inti]["Selected"]) == "1")
                        {
                            GrdAlternateApplicable.Rows[intr].Cells[5].Value = true;
                        }
                        else
                        {
                            GrdAlternateApplicable.Rows[intr].Cells[5].Value = false;
                        }
                       // GrdAlternateApplicable.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["Selected"].ToString();                       
                        intr += 1;
                    }
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGridAlternateMat(DataTable DataTab, String st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GridBOM.CurrentRow.Cells[1].Value)) && !string.IsNullOrEmpty(Convert.ToString(GridBOM.CurrentRow.Cells[3].Value)))
                {
                    String str = null;
                    str = DataTab.ToString();

                    if (st == "DtData2")
                    {
                        GrdAlterBom.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData2.Rows[inti]["PartCode"].ToString() == TxtItemCode.Text && (DtData2.Rows[inti]["MaterialCode"].ToString() == GridBOM.CurrentRow.Cells[3].Value.ToString())))
                            {
                                GrdAlterBom.Rows.Add();
                                GrdAlterBom.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialType"].ToString();
                                GrdAlterBom.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["CategoryCode"].ToString();
                                GrdAlterBom.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["CategoryName"].ToString();
                                GrdAlterBom.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["AlterMaterialCode"].ToString();
                                GrdAlterBom.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["AlterMaterialName"].ToString();
                                GrdAlterBom.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["MaterialShape"].ToString();
                                GrdAlterBom.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdAlterBom.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Standard"].ToString();
                                GrdAlterBom.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Grade"].ToString();
                                GrdAlterBom.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["FGWeight"].ToString();
                                GrdAlterBom.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdAlterBom.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdAlterBom.Rows[intr].Cells[12].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdAlterBom.Rows[intr].Cells[13].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdAlterBom.Rows[intr].Cells[14].Value = DataTab.Rows[inti]["NCPB"].ToString();
                                GrdAlterBom.Rows[intr].Cells[15].Value = DataTab.Rows[inti]["SectionWeight"].ToString();
                                GrdAlterBom.Rows[intr].Cells[16].Value = DataTab.Rows[inti]["BlankWeight"].ToString();
                                GrdAlterBom.Rows[intr].Cells[17].Value = DataTab.Rows[inti]["ScrapPer"].ToString();
                                intr += 1;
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
        private void GrdAlterBom_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAlterBom.CurrentCell.ColumnIndex == 1 || GrdAlterBom.CurrentCell.ColumnIndex == 3)
                {
                    LBLPRESS.Visible = true;
                }
                LBLINSERT.Visible = true;
                LBLDEl.Visible = true;
                if (GrdAlterBom.RowCount > 1)
                {
                    LBLDEl.Visible = true;
                }
                else
                {
                    LBLDEl.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAlterBom_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdAlterBom.CurrentCell.ColumnIndex == 1 || GrdAlterBom.CurrentCell.ColumnIndex == 3)
                {
                    LBLPRESS.Visible = false;
                }
                LblInsRow.Visible = true;
                if (GrdAlterBom.RowCount > 1)
                {
                    LBLDEl.Visible = true;
                }
                else
                {
                    LBLDEl.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAlterBom_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

            try
            {
                SW.SWRowHeaderNo(GrdAlterBom);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdAlterBom_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtMasterBatch_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMasterBatch.Text, e);
        }

        private void TxtShotWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMasterBatch.Text, e);
        }

        private void TxtRunner_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtRunner.Text, e);
        }

        private void TxtSingleCom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtMasterBatch.Text, e);
        }

        private void TxtBatchRatio_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtBatchRatio.Text, e);
        }

        private void GrdAlterBom_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void BtnApplOk_Click(object sender, EventArgs e)
        {
            DataTable_Read3();
            PnlAlterapp.Visible = false;
            PnlAlterapp.SendToBack();
            GrpAlterBom.Visible = false;
            GrpBomDetails.Visible = true;
            GrdAlterBom.Visible = false;
            //GrdBom.VirtualMode = true;

            GrpBomDetails.Visible = true;
            GridBOM.Visible = true;


            groupBox3.Visible = true;
            groupBox1.Visible = true;
                   
        }

        private void BtnApplCancel_Click(object sender, EventArgs e)
        {
            PnlAlterapp.Visible = false;
            GrdAlternateApplicable.Rows.Clear();
            PnlAlterapp.SendToBack();
        }

        private void txtitemweight_TextChanged(object sender, EventArgs e)
        {

        }

     

      

        
    }
}