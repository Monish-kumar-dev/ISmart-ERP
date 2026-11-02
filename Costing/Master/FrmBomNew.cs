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
    public partial class FrmBomNew : Form
    {
        // Testing Purpose adding some more 
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //int Count = 0;
        String StrAction, ErrorResult, TmpInc;

        int PndFlag = 1;
        int _intIncNo, _RevIncNo;
        String TmprevInc;
        private static string CostEstimationNo, RefWoNo = "";

        DataTable DtAllocate1 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataRow DRow1;

        public FrmBomNew()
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
                        SW.SWComSearch("select distinct ItemCode,ItemName,customerpartno from Tbl_ItemHd where Itemcode in(select distinct ItemCode from Tbl_ItemApproval) and MainGroup='FG' ", "BOM", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Group":
                        SW.SWComSearch("select distinct CategoryCode,CategoryName from Tbl_MaterialCategoryNew", "Group", "CategoryCode", "CategoryName", this, "", "Group Code", "Group Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("selecT CustomerCode,CustomerName  from Tbl_CustomerHt", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    
                    case "Material":
                       // SW.SWComSearch("select distinct ItemCode,ItemName,UOM,customerpartno from Tbl_ItemHd where MainGroup='" + Convert.ToString(GridBOM.CurrentRow.Cells[0].Value) + "' and ItemCode not in(select distinct ItemCode from Tbl_ItemHd where ItemCode='" + TxtItemCode.Text + "')", "Material", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select  a.Matcode,a.Matname,a.Uom,b.CustomerPartNo  from Tbl_MaterialHt a,Tbl_ItemHd b where a.Matcode=b.ItemCode and b.MainGroup='" + Convert.ToString(GridBOM.CurrentRow.Cells[0].Value) + "' and b.ItemCode not in(select distinct ItemCode from Tbl_ItemHd where ItemCode='" + TxtItemCode.Text + "')", "Material", "a.Matcode", "a.MatName", this, "where", "Item Code", "Item Name", "Desc", "a.UOM", "UOM", "b.customerpartno", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "BOMRev":
                        SW.SWComSearch("select distinct a.PartCode,b.ItemName,b.customerpartno,a.BomNo from Tbl_BOMNewHd a,Tbl_ItemHd b where a.PartCode=b.ItemCode", "BOMRev", "a.PartCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Desc", "b.customerpartno", "Customer PartNo","a.BomNo", "Bom No", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "MatCategory":
                        SW.SWComSearch(" select distinct CategoryCode,CategoryName from Tbl_MaterialCategoryNew", "MatCategory", "CategoryCode", "CategoryName", this, "", "Category Code", "Category Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                        //TxtIssueNo.Text = FrmView.ListSubVar1;
                        //TxtIssueDate.Text = FrmView.ListSubVar2;
                        //txtCustomerCode.Text = FrmView.ListSubVar3;
                        GridBOM.Focus();
                        BtnProcess.Visible = true;
                        break;

                    case "Group":
                        int RowCount = GridBOM.RowCount;
                        if ((GridBOM.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridBOM.RowCount;
                            GridBOM.Rows.Add();
                            GridBOM.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GridBOM.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GridBOM.Rows[RowCount - 1].Cells[2].Value = "";
                            GridBOM.Rows[RowCount - 1].Cells[3].Value = "";
                            GridBOM.Rows[RowCount - 1].Cells[2].Selected = true;
                            GridBOM.CurrentCell = GridBOM.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            GridBOM.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GridBOM.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GridBOM.CurrentRow.Cells[2].Value = "";
                            GridBOM.CurrentRow.Cells[3].Value = "";
                            GridBOM.CurrentRow.Cells[2].Selected = true;
                            GridBOM.CurrentCell = GridBOM.CurrentRow.Cells[2];
                        }
                        break;

                    case "MatCategory":
                        RowCount = GridBOM.RowCount;
                        if ((GridBOM.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridBOM.RowCount;
                            GridBOM.Rows.Add();
                            GridBOM.Rows[RowCount - 1].Cells[4].Value = FrmView.listvar;
                            GridBOM.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar;

                            GridBOM.Rows[RowCount - 1].Cells[6].Selected = true;
                            GridBOM.CurrentCell = GridBOM.Rows[RowCount - 1].Cells[6];
                        }
                        else
                        {
                            GridBOM.CurrentRow.Cells[4].Value = FrmView.listvar;
                            GridBOM.CurrentRow.Cells[5].Value = FrmView.ListSubVar;

                            GridBOM.CurrentRow.Cells[6].Selected = true;
                            GridBOM.CurrentCell = GridBOM.CurrentRow.Cells[6];
                        }
                        break;

                    case "Material":
                        RowCount = GridBOM.RowCount;
                        if ((GridBOM.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GridBOM, FrmView.listvar, 2))
                            {
                                RowCount = GridBOM.RowCount;
                                GridBOM.Rows.Add();
                                GridBOM.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GridBOM.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                                GridBOM.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar1;
                                GridBOM.Rows[RowCount - 1].Cells[7].Selected = true;
                                GridBOM.CurrentCell = GridBOM.Rows[RowCount - 1].Cells[7];
                                ShowMaterial(RowCount - 1);
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GridBOM, FrmView.listvar, 2))
                            {
                                GridBOM.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GridBOM.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                                GridBOM.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                                GridBOM.CurrentRow.Cells[7].Selected = true;
                                GridBOM.CurrentCell = GridBOM.CurrentRow.Cells[7];
                                ShowMaterial(GridBOM.CurrentRow.Index);
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }


                        break;

                    case "BOMRev":
                        txtSbomNo.Text = FrmView.ListSubVar2;
                        TxtSItemCode.Text = FrmView.listvar;
                        break;

                    case "Customer":
                        txtCustomerCode.Text = FrmView.listvar;
                        txtCustomerName.Text = FrmView.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHdTable(string PartCode, string FlagType, int RevisionNo,string BomNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMNewSelect(PartCode, FlagType, RevisionNo,BomNo);
                if (Dt.Rows.Count > 0)
                {
                    TxtItemCode.Text = Dt.Rows[0]["PartCode"].ToString();
                    TxtItemName.Text = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text, "", "", "", "");
                    txtCustRev.Text = RevisionNo.ToString();
                    TxtWeight.Text = Dt.Rows[0]["Weights"].ToString();
                    txtCustomerCode.Text = Dt.Rows[0]["Customercode"].ToString();
                    txtCustomerName.Text = Dt.Rows[0]["CustomerName"].ToString();
                    
                    if (string.IsNullOrEmpty(Convert.ToString(Dt.Rows[0]["BomDate"])) && string.IsNullOrWhiteSpace(Convert.ToString(Dt.Rows[0]["BomDate"])))
                    {
                        TxtBomdt.Text = "";
                    }
                    else
                    {
                        TxtBomdt.Text = (Convert.ToDateTime(Dt.Rows[0]["BomDate"]).ToString("dd/MM/yyyy"));
                    }
                    ChkRev.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string PartCode, string FlagType, int RevisionNo,string BomNo)
        {
            try
            {
                DataTable Dt = new DataTable();
                Dt = BL.BOMNewSelect(PartCode, "SelectDt", RevisionNo, BomNo);
                if (Dt.Rows.Count > 0)
                {
                    GridBOM.Rows.Clear();
                    for (int i = 0; i < Dt.Rows.Count; i++)
                    {
                        GridBOM.Rows.Add();
                        GridBOM.Rows[i].Cells[0].Value = Dt.Rows[i]["CategoryCode"].ToString();
                        GridBOM.Rows[i].Cells[1].Value = Dt.Rows[i]["CategoryName"].ToString();
                        GridBOM.Rows[i].Cells[2].Value = Dt.Rows[i]["MaterialCode"].ToString();
                        GridBOM.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialName"].ToString();
                        GridBOM.Rows[i].Cells[4].Value = Dt.Rows[i]["MatCategoryCode"].ToString();
                        GridBOM.Rows[i].Cells[5].Value = SW.SWGet_Name("CategoryName", "Tbl_MaterialCategoryNew", "CategoryCode", Dt.Rows[i]["MatCategoryCode"].ToString());
                        GridBOM.Rows[i].Cells[6].Value = Dt.Rows[i]["MaterialShape"].ToString();
                        GridBOM.Rows[i].Cells[7].Value = Dt.Rows[i]["UOM"].ToString();
                        GridBOM.Rows[i].Cells[8].Value = Dt.Rows[i]["Standard"].ToString();
                        GridBOM.Rows[i].Cells[9].Value = Dt.Rows[i]["Grade"].ToString();
                        GridBOM.Rows[i].Cells[10].Value = Dt.Rows[i]["FGWeight"].ToString();
                        GridBOM.Rows[i].Cells[11].Value = Dt.Rows[i]["Quantity"].ToString();
                        GridBOM.Rows[i].Cells[12].Value = Dt.Rows[i]["Length"].ToString();
                        GridBOM.Rows[i].Cells[13].Value = Dt.Rows[i]["Width"].ToString();
                        GridBOM.Rows[i].Cells[14].Value = Dt.Rows[i]["Thickness"].ToString();
                        GridBOM.Rows[i].Cells[15].Value = Dt.Rows[i]["NCPB"].ToString();
                        GridBOM.Rows[i].Cells[16].Value = Dt.Rows[i]["SectionWeight"].ToString();
                        GridBOM.Rows[i].Cells[17].Value = Dt.Rows[i]["BlankWeight"].ToString();
                        GridBOM.Rows[i].Cells[18].Value = Dt.Rows[i]["ScrapPer"].ToString();
                        ChkRev.Visible = false;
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
                Dt = BL.BOMNewSelect("", "Fill", 0,"");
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
                        GrdBom.Rows[i].Cells[5].Value = Dt.Rows[i]["CustomerName"].ToString();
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
                Dt = BL.BOMNewSelect("", "FillShow", 0,"");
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
                        GrdBom.Rows[i].Cells[5].Value = Dt.Rows[i]["CustomerName"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //public void DisplayInner(string PartCode, string FlagType)
        //{
        //    try
        //    {
        //        GrdAlterMat.Rows.Clear();
        //        DataTable Dt = new DataTable();
        //        Dt = BL.BOMSelect(PartCode, "SelectInner");
        //        if (Dt.Rows.Count > 0)
        //        {
        //            for (int i = 0; i < Dt.Rows.Count; i++)
        //            {
        //                GrdAlterMat.Rows.Add();
        //                GrdAlterMat.Rows[i].Cells[0].Value = Dt.Rows[i]["AlterGroupCode"].ToString();
        //                GrdAlterMat.Rows[i].Cells[1].Value = Dt.Rows[i]["AlterGroupName"].ToString();
        //                GrdAlterMat.Rows[i].Cells[2].Value = Dt.Rows[i]["AlterMaterialCode"].ToString();
        //                GrdAlterMat.Rows[i].Cells[3].Value = Dt.Rows[i]["AlterMaterialName"].ToString();
        //                GrdAlterMat.Rows[i].Cells[4].Value = Dt.Rows[i]["CutLength"].ToString();
        //                GrdAlterMat.Rows[i].Cells[5].Value = Dt.Rows[i]["CutAllowance"].ToString();
        //                GrdAlterMat.Rows[i].Cells[6].Value = Dt.Rows[i]["EndBit"].ToString();
        //                GrdAlterMat.Rows[i].Cells[7].Value = Dt.Rows[i]["Norms"].ToString();
        //                GrdAlterMat.Rows[i].Cells[8].Value = Dt.Rows[i]["UOM"].ToString();
        //                GrdAlterMat.Rows[i].Cells[9].Value = Dt.Rows[i]["EndKgs"].ToString();
        //                GrdAlterMat.Rows[i].Cells[10].Value = Dt.Rows[i]["Weight"].ToString();
        //                GrdAlterMat.Rows[i].Cells[11].Value = Dt.Rows[i]["CustNorms"].ToString();
        //                GrdAlterMat.Rows[i].Cells[12].Value = Dt.Rows[i]["Scrap"].ToString();
        //                GrdAlterMat.Rows[i].Cells[13].Value = Dt.Rows[i]["FcWeight"].ToString();
        //                GrdAlterMat.Rows[i].Cells[14].Value = Dt.Rows[i]["Stand"].ToString();
        //                GrdAlterMat.Rows[i].Cells[15].Value = Dt.Rows[i]["Grade"].ToString();
        //                ChkRev.Visible = true;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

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

            //DtData.Columns.Add(new DataColumn("BOMNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CategoryCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("CategoryName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(String)));
            DtData.Columns.Add(new DataColumn("MatCategoryCode", typeof(String)));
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

            DtData.Rows.Clear();
            //string com = TxtBomNo.Text + '/' + TxtAccYear.Text;
            for (int i = 0; i < GridBOM.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();

                //DRow["BOMNo"] = com.ToString();
                DRow["PartCode"] = TxtItemCode.Text;
                DRow["CategoryCode"] = Convert.ToString(GridBOM.Rows[i].Cells[0].Value);
                DRow["CategoryName"] = Convert.ToString(GridBOM.Rows[i].Cells[1].Value);
                DRow["MaterialCode"] = Convert.ToString(GridBOM.Rows[i].Cells[2].Value);
                DRow["MaterialName"] = Convert.ToString(GridBOM.Rows[i].Cells[3].Value);
                DRow["MatCategoryCode"] = Convert.ToString(GridBOM.Rows[i].Cells[4].Value);
                DRow["MaterialShape"] = Convert.ToString(GridBOM.Rows[i].Cells[6].Value);
                DRow["UOM"] = Convert.ToString(GridBOM.Rows[i].Cells[7].Value);
                DRow["Standard"] = Convert.ToString(GridBOM.Rows[i].Cells[8].Value);
                DRow["Grade"] = Convert.ToString(GridBOM.Rows[i].Cells[9].Value);
                DRow["FGWeight"] = Convert.ToString(GridBOM.Rows[i].Cells[10].Value);
                DRow["Quantity"] = Convert.ToString(GridBOM.Rows[i].Cells[11].Value);
                DRow["Length"] = Convert.ToString(GridBOM.Rows[i].Cells[12].Value);
                DRow["Width"] = Convert.ToString(GridBOM.Rows[i].Cells[13].Value);
                DRow["Thickness"] = Convert.ToString(GridBOM.Rows[i].Cells[14].Value);
                DRow["NCPB"] = Convert.ToString(GridBOM.Rows[i].Cells[15].Value);
                DRow["SectionWeight"] = Convert.ToString(GridBOM.Rows[i].Cells[16].Value);
                DRow["BlankWeight"] = Convert.ToString(GridBOM.Rows[i].Cells[17].Value);
                DRow["ScrapPer"] = Convert.ToString(GridBOM.Rows[i].Cells[18].Value);
                DRow["SINO"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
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

                DtAllocate1 = DtData1;
                dt = BL.BOMNewinsert(TxtItemCode.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Srevflag,
                txtCustRev.Text, txtRevDt.Text, TxtRevReason.Text, TxtIssueNo.Text, TxtIssueDate.Text, FlagType, DtAllocate, TxtBomNo.Text, TxtincNo.Text, TxtWeight.Text, TxtBomdt.Text,txtCustomerCode.Text,txtCustomerName.Text);

                ErrorResult = BL.checkErrorinDatatable(dt);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();

                    GridBOM.Rows.Clear();

                    SW.SWCntrlsClear(this);

                    SW.SetFunctionalrights("Costing", "BOM New");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    //CodeGen();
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
                    //TxtConsumables.Text = MdlAuto.StrUserName;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
        }

        private void GrdBom_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdBom.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdBom.CurrentCell.ColumnIndex == 6)
                    {
                        SW.SetFunctionalrights("Costing", "BOM New");
                        //FrmBOM_Activated("", e);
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

                        DisplayHdTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectHd", 0, Convert.ToString(GrdBom.CurrentRow.Cells[4].Value));
                        DisplayDtTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectDt", 0, Convert.ToString(GrdBom.CurrentRow.Cells[4].Value));
                        //DisplayInner(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectInner");
                        //DisplayDtRevTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectRev");
                        TbCtrlBom.SelectedTab = Add;
                        TxtItemCode.Focus();
                        ChkRev.Visible = false;
                        BtnSubmit.Visible = true;
                        ChkRev.Enabled = true;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdBom.CurrentCell.ColumnIndex == 7)
                    {
                         
                            if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() != "")
                            {
                                SW.SetFunctionalrights("Costing", "BOM New");
                                //FrmBOM_Activated("", e);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allow", CompanyName);
                                    return;
                                }
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.BOMNewSelect(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "Delete", 0, Convert.ToString(GrdBom.CurrentRow.Cells[4].Value));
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                //SW.VisibleF1Hlp(label7, lbldate, 0);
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
                //SW.VisibleF1Hlp(label8, lbldate, 0);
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

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {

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
                SW.SetFunctionalrights("Costing", "BOM New");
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


                    //CodeGen();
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


        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtEffDate.Text != "")
                //{
                //    if (Convert.ToString(TxtEffDate.Text) != "" && Convert.ToString(txtRevDt.Text) != "")
                //    {
                //        if (SW.EntryDtChk("Effective Date", Convert.ToDateTime(txtRevDt.Text), Convert.ToDateTime(TxtEffDate.Text), "Revision Date") == false)
                //        {
                //            TxtEffDate.Clear();
                //            TxtEffDate.Focus();
                //        }
                //    }
                //}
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
                    //BtnBom.Visible = true;
                }
                else
                {
                    StrAction = "Update";
                    //BtnBom.Visible = false;

                    //if (SW.ChkReverseData("This Item ", "Tbl_BomApproval", "ItemCode", TxtItemCode.Text, "RevNo", txtCustRev.Text, "Bom Approval") == false)
                    //{
                    //    return;
                    //}
                    //if (PndFlag == 0)
                    //{
                    //    MessageBox.Show("Close Pending JobCard ", SW.strCompanyName);
                    //    return;
                    //}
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
                SW.SetFunctionalrights("Costing", "BOM New");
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
                    //CodeGen();
                    TxtItemCode.Focus();
                    ChkRev.Visible = false;
                    ChkRev.Enabled = false;

                    //TxtEffDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //BtnBom.Visible = true;
                    //TxtConsumables.Text = MdlAuto.StrUserName;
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                    Dt = BL.BOMNewSelect(FrmView.listvar, "SelectHd", 0,"");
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



        //private void GrdBom_CellContentClick(object sender, DataGridViewCellEventArgs e)
        //{
        //    try
        //    {
        //        if (Convert.ToString(GrdBom.CurrentRow.Cells[0].Value) != "")
        //        {
        //            if (GrdBom.CurrentCell.ColumnIndex == 2)
        //            {
        //                StrAction = "Update";
        //                BtnSubmit.Text = "&Update";
        //                TxtItemCode.Text = Convert.ToString(GrdBom.CurrentRow.Cells[0].Value);
        //                TxtItemName.Text = Convert.ToString(GrdBom.CurrentRow.Cells[1].Value);
        //                DisplayHdTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectHd");
        //                DisplayDtTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectDt");
        //                //DisplayInner(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectInner");
        //                DisplayDtRevTable(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "SelectRev");
        //                TbCtrlBom.SelectedTab = Add;
        //                TxtItemCode.Focus();
        //                ChkRev.Visible = true;
        //                ChkRev.Enabled = true;
        //                SW.SWFormButtonStatus(this, "Update");
        //            }
        //            else if (GrdBom.CurrentCell.ColumnIndex == 3)
        //            {
        //                if (SW.ChkReverseData("This Item Code", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "", "", "Flow Process"))
        //                {
        //                    //if (SW.ChkReverseData("This Part No", "Tbl_CustGrnDt", "PartNo", Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "", "", "Customer GRN"))
        //                    {
        //                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
        //                        {
        //                            String StrDeleteErrorResult;
        //                            DataTable DeleteDtData = new DataTable();
        //                            DeleteDtData = BL.BOMNewSelect(Convert.ToString(GrdBom.CurrentRow.Cells[0].Value), "Delete");
        //                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
        //                            if (StrDeleteErrorResult == "547")
        //                            {
        //                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
        //                            }
        //                            else if (StrDeleteErrorResult == "No Error")
        //                            {
        //                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //                                TxtSItemCode.Clear();
        //                                FillGrid();
        //                            }
        //                            else
        //                            {
        //                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
        //                            }                                                                      
        //                        }
        //                    }
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void TbCtrlBom_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlBom.SelectedTab.Text == "Edit")
                {

                    GridBOM.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    Codegen();
                    //txtCustRev.Visible = true;
                    //txtRevDt.Visible = true;
                    //TxtConsumables.Text = MdlAuto.StrUserName;
                }
                else if (TbCtrlBom.SelectedTab.Text == "Cancel")
                {

                    GridBOM.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    FillGrid();
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    Codegen();
                    //TxtConsumables.Text = MdlAuto.StrUserName;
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
                    Callsearch("BOM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                    FrmV.Show(this);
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                        FrmV.Show(this);
                    }
                    if (GridBOM.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                        FrmV.Show(this);
                    }
                    if (GridBOM.CurrentCell.ColumnIndex == 4)
                    {
                        Callsearch("MatCategory");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                        FrmV.Show(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridBOM);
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
                if (GridBOM.CurrentCell.ColumnIndex == 0 || GridBOM.CurrentCell.ColumnIndex == 2 || GridBOM.CurrentCell.ColumnIndex == 4)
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
                if (GridBOM.CurrentCell.ColumnIndex == 0 || GridBOM.CurrentCell.ColumnIndex == 2 || GridBOM.CurrentCell.ColumnIndex == 4)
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBOM_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (GridBOM.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("Group");
            //          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
            //        FrmV.Show(this);
            //    }
            //    if (GridBOM.CurrentCell.ColumnIndex == 2)
            //    {
            //        Callsearch("Material");
            //          SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP2_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                //TxtEffDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                if (GridBOM.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Group");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                    FrmV.Show(this);
                }
                else if (GridBOM.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                    FrmV.Show(this);
                }
                else if (GridBOM.CurrentCell.ColumnIndex == 4)
                {
                    Callsearch("MatCategory");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                    FrmV.Show(this);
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
                    if (GridBOM.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Group");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                        FrmV.Show(this);
                    }
                    if (GridBOM.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                        FrmV.Show(this);
                    }
                    if (GridBOM.CurrentCell.ColumnIndex == 4)
                    {
                        Callsearch("MatCategory");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                    Dt = BL.BOMNewSelect(TxtSItemCode.Text, "SelectHd", 0,txtSbomNo.Text);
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
                            GrdBom.Rows[i].Cells[5].Value = Dt.Rows[i]["CustomerName"].ToString();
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

        private void TxtItemCode_Validated(object sender, EventArgs e)
        {
            try
            {
                //if (TxtItemCode.Text != "")
                //{
                //    if (StrAction == "Save")
                //    {
                //        if (SW.ChkRepeatData("Tbl_BOMHd", "ItemCode", TxtItemCode.Text) == false)
                //        {
                //            TxtItemCode.Text = "";
                //            TxtItemCode.Focus();
                //        }
                //    }
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("BOMRev");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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
                SW.SetFunctionalrights("Costing", "BOM New");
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

                SW.SetFunctionalrights("Costing", "BOM New");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtItemCode.Focus();
                labhelp.Visible = false;

                //TxtIssueNo.Focus();
                lblRevReason.Visible = false;
                TxtRevReason.Visible = false;
                //LblS1.Visible = false;
                //TxtConsumables.Text = MdlAuto.StrUserName;
                //CodeGen();

                DtData1.Columns.Add(new DataColumn("FlagPart", typeof(String)));
                DtData1.Columns.Add(new DataColumn("FlagTool", typeof(String)));
                DtData1.Columns.Add(new DataColumn("PartCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("GroupCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("MatCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AlterGroupCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AlterGroupName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AlterMaterialCode", typeof(String)));
                DtData1.Columns.Add(new DataColumn("AlterMaterialName", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CutLength", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CutAllowance", typeof(String)));
                DtData1.Columns.Add(new DataColumn("EndBit", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Norms", typeof(String)));
                DtData1.Columns.Add(new DataColumn("UOM", typeof(String)));
                DtData1.Columns.Add(new DataColumn("EndKgs", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Weight", typeof(String)));
                DtData1.Columns.Add(new DataColumn("CustNorms", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Scrap", typeof(String)));
                DtData1.Columns.Add(new DataColumn("FcWeight", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Stand", typeof(String)));
                DtData1.Columns.Add(new DataColumn("Grade", typeof(String)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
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
                dtH = BL.BOMNewSelect(TxtItemCode.Text, "ApprovalPending", 0,"");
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
                    //LblS1.Visible = true;

                    DTP1.Visible = true;
                    txtRevDt.Visible = true;
                    int count = 0;

                    SqlConnection con;
                    con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' From Tbl_BOMNewRev Where PartCode='" + TxtItemCode.Text + "'", con);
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
                    //LblS1.Visible = false;

                    int count = 0;
                    SqlConnection con;
                    con = SW.SwotConnection();
                    con.Open();
                    SqlCommand cmd = new SqlCommand("Select  MAX(CONVERT(numeric(18,0),RevNo))  as 'RevNo' From Tbl_BOMNewRev Where PartCode='" + TxtItemCode.Text + "'", con);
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

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtRevReason_TextChanged(object sender, EventArgs e)
        {

        }


        public void Codegen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                DataTable dt = new DataTable();
                dt = BL.BOMNewSelect("", "MaxIncNo", 0,"");
                if (dt.Rows.Count > 0)
                {
                    if (Convert.ToInt32(dt.Rows[0]["IncNo"]) == 0)
                    {
                        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                        TxtincNo.Text = Convert.ToString(incno + 1);
                        TxtBomNo.Text = "BO" + "0001";//+ Convert.ToString(String.Format("{0:D2}",incno));
                        TxtBomdt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        int incno = Convert.ToInt32(dt.Rows[0]["IncNo"]);
                        TxtincNo.Text = Convert.ToString(incno + 1);
                        TxtBomNo.Text = "BO" + Convert.ToString(String.Format("{0:D4}", incno + 1));
                        TxtBomdt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    }
                }
            }
        }

        private void TxtWeight_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(TxtWeight.Text, e);
        }

        private void dateTimePicker1_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {

                TxtBomdt.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBomdt_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtBomdt);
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

        private void txtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                 
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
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

        private void txtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    
                        Callsearch("Customer");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                        FrmV.Show(this);
                        e.Handled = true;
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void txtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                 
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BOM New");
                    FrmV.Show(this);
                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }


        private void ShowMaterial(int RowNo)
        {

            DataTable dtgrid = new DataTable();
            dtgrid = BL.BOMNewSelect(Convert.ToString(GridBOM.CurrentRow.Cells[2].Value), "Material", 0, "");
            if (dtgrid.Rows.Count > 0)
            {

                GridBOM.Rows[RowNo].Cells[6].Value = dtgrid.Rows[0]["MatType"].ToString();
                GridBOM.Rows[RowNo].Cells[8].Value = dtgrid.Rows[0]["Stand"].ToString();
                GridBOM.Rows[RowNo].Cells[9].Value = dtgrid.Rows[0]["Grad"].ToString();
              
                GridBOM.Rows[RowNo].Cells[12].Value = dtgrid.Rows[0]["Length"].ToString();
                GridBOM.Rows[RowNo].Cells[13].Value = dtgrid.Rows[0]["width"].ToString();
                GridBOM.Rows[RowNo].Cells[14].Value = dtgrid.Rows[0]["Thickness"].ToString();

            }


        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            DataTable DtFGMaterial = new DataTable();
            DtFGMaterial = BL.FGMaterial(TxtItemCode.Text, "", "FGItem", "", "", "",MdlAuto.SystemIP);
            if (DtFGMaterial.Rows.Count > 0)
            {
                GridBOM.Rows.Clear();
                for (int i = 0; i < DtFGMaterial.Rows.Count; i++)
                {
                    GridBOM.Rows.Add();
                    GridBOM.Rows[i].Cells[0].Value = DtFGMaterial.Rows[i]["CategoryCode"].ToString();
                    GridBOM.Rows[i].Cells[1].Value = DtFGMaterial.Rows[i]["CategoryName"].ToString();
                    GridBOM.Rows[i].Cells[2].Value = DtFGMaterial.Rows[i]["ItemCode"].ToString();
                    GridBOM.Rows[i].Cells[3].Value = DtFGMaterial.Rows[i]["Matname"].ToString();
                    GridBOM.Rows[i].Cells[4].Value = DtFGMaterial.Rows[i]["CategoryCode"].ToString();
                    GridBOM.Rows[i].Cells[5].Value = DtFGMaterial.Rows[i]["CategoryName"].ToString();
                    GridBOM.Rows[i].Cells[6].Value = DtFGMaterial.Rows[i]["Mattype"].ToString();
                    GridBOM.Rows[i].Cells[7].Value = DtFGMaterial.Rows[i]["UOM"].ToString();
                    GridBOM.Rows[i].Cells[8].Value = DtFGMaterial.Rows[i]["Stand"].ToString();
                    GridBOM.Rows[i].Cells[9].Value = DtFGMaterial.Rows[i]["Grad"].ToString();
                    GridBOM.Rows[i].Cells[10].Value = DtFGMaterial.Rows[i]["ComponentFinishWgt"].ToString();
                    GridBOM.Rows[i].Cells[11].Value = DtFGMaterial.Rows[i]["NeedQty"].ToString();
                    GridBOM.Rows[i].Cells[12].Value = DtFGMaterial.Rows[i]["Length"].ToString();
                    GridBOM.Rows[i].Cells[13].Value = DtFGMaterial.Rows[i]["Width"].ToString();
                    GridBOM.Rows[i].Cells[14].Value = DtFGMaterial.Rows[i]["Thickness"].ToString();
                    GridBOM.Rows[i].Cells[15].Value = DtFGMaterial.Rows[i]["NCPB"].ToString();
                    GridBOM.Rows[i].Cells[16].Value = DtFGMaterial.Rows[i]["SectionWeight"].ToString();
                    GridBOM.Rows[i].Cells[17].Value = DtFGMaterial.Rows[i]["ComponentFinishWgt"].ToString();
                    GridBOM.Rows[i].Cells[18].Value = "0.00";
                }
            }

           BtnProcess.Visible = false;
        }

        private void TxtItemCode_TextChanged(object sender, EventArgs e)
        {


        }

    }
}