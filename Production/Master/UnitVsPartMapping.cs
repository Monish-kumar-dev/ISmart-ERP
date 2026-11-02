using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public partial class UnitVsPartMapping : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataRow DRow2;
        DataTable DtAllocate2 = new DataTable();
        public UnitVsPartMapping()
        {
            InitializeComponent();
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
                }
                if (SW.ValidateForm(this))
                {
                    if (TxtLocationCode.Text != "")
                    {
                        if (Convert.ToString(GrdUnitVsPart.CurrentRow.Cells[0].Value) != "")
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                        else
                        {
                            MessageBox.Show("FG ItemCode Should Not Be Empty ", SW.strCompanyName);
                            return;

                        }
                    }
                    else
                    {
                        MessageBox.Show("UnitCode Should Not Be Empty ", SW.strCompanyName);
                        return;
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
        private void InsertTable(string Type)
        {
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("UnitCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("FGItemcode", typeof(String)));
            DtData.Columns.Add(new DataColumn("FGItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("FGCustPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(String)));
            DtData.Columns.Add(new DataColumn("CustPartNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            for (int i = 0; i < GrdUnitVsPart.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["UnitCode"] = TxtLocationCode.Text;
                DRow["FGItemcode"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[0].Value);
                DRow["FGItemName"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[1].Value);
                DRow["FGCustPartNo"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[2].Value);
                DRow["MaterialCode"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[3].Value);
                DRow["MaterialName"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[4].Value);
                DRow["CustPartNo"] = Convert.ToString(GrdUnitVsPart.Rows[i].Cells[5].Value);
                DRow["SINo"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
          
            DtInsert = BL.UnitVsPartMapping(TxtLocationCode.Text,TxtLocationName.Text, SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type,DtAllocate);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                if (MdlAuto.ModuleName == "Production")
                {
                    SW.SetFunctionalrights("Production", "UnitVsPartMapping");
                }

                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                GrdUnitVsPart.Rows.Clear();
                FillGrid();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.UnitVsPartMapping1("Get", TxtLocationCode.Text, textBox4.Text, textBox6.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["UnitCode"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["UnitName"].ToString();
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["Itemcode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdOperation);

        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("UnitCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                FrmV.ShowDialog(this);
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
                lbls1.Visible = true;
                label3.Visible = true;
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
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("UnitCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                        FrmV.ShowDialog(this);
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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("UnitCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                lbls1.Visible = false;
                label3.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "UnitCode":
                        SW.SWComSearch("select distinct LocationCode,LocationName from tbl_location where 1=1", "UnitCode", "LocationCode", "LocationName", this, "where", "Unit Code", "Unit Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "ItemCode":
                    //    SW.SWComSearch("select distinct b.itemCode,b.ItemName,b.CustomerPartNo from  tbl_itemhd b where 1=1", 
                    //        "ItemCode", "b.itemcode", "b.ItemName",
                    //        this, "where", "Item Code", "Item Name", "Asc", "b.customerpartno", "Customer PartNo", "", "", "", " ", "", " ", "", "", "", 0, "");
                    //    break;
                    case "ItemCode":
                        //////SW.SWComSearch(
                        //////   "SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo " +
                        //////   "FROM tbl_bomdt a " +
                        //////   "INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode " +
                        //////   "WHERE a.CategoryCode = 'cp' " +
                        //////   "AND NOT EXISTS ( " +
                        //////       "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                        //////       "WHERE c.ItemCode = a.PartCode " +
                        //////       "AND c.MaterialCode = a.MaterialCode" +
                        //////   ")",
                        //////   "ItemCode", "a.PartCode", "b.ItemName",
                        //////   this, "where", "Item Code", "Item Name", "desc",
                        //////   "b.CustomerPartNo", "Customer PartNo",
                        //////   "", "", "", " ", "", " ", "", "", "", 0, "");
                        ////SW.SWComSearch(
                        //// "SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo " +
                        //// "FROM tbl_bomdt a " +
                        //// "INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode " +
                        //// "WHERE a.CategoryCode = 'cp' " +
                        //// "AND NOT EXISTS (" +
                        ////     "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                        ////     "WHERE c.MaterialCode = a.PartCode" +
                        //// ") ",
                        //// "ItemCode", "a.PartCode", "b.ItemName",
                        //// this, "where", "Item Code", "Item Name", "desc",
                        //// "b.CustomerPartNo", "Customer PartNo",
                        //// "", "", "", " ", "", " ", "", "", "", 0, "");
                        //SW.SWComSearch(
                        //           "SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo " +
                        //           "FROM tbl_bomdt a " +
                        //           "INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode " +
                        //           "WHERE a.PartCode LIKE 'fg%' " +
                        //           "AND NOT EXISTS (" +
                        //               "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                        //               "WHERE c.MaterialCode = a.PartCode" +
                        //           ") ",
                        //           "ItemCode", "a.PartCode", "b.ItemName",
                        //           this, "where", "Item Code", "Item Name", "desc",
                        //           "b.CustomerPartNo", "Customer PartNo",
                        //           "", "", "", " ", "", " ", "", "", "", 0, ""
                        //       );

                        //SW.SWComSearch(
                        //         " select DISTINCT a.PartCode, a.ItemName, a.CustomerPartNo from (SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo,a.MaterialCode FROM tbl_bomdt a INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode WHERE    a.PartCode LIKE '%fg%' and a.PartCode+a.MaterialCode  NOt in (SELECT Itemcode+MaterialCode FROM Tbl_UnitVsPartMapping))a ",
                        //         "ItemCode", "a.PartCode", "a.ItemName",
                        //         this, "where", "Item Code", "Item Name", "desc",
                        //         "a.CustomerPartNo", "Customer PartNo",
                        //         "", "", "", " ", "", " ", "", "", "", 0, ""
                        //     );

                        SW.SWComSearch("select DISTINCT a.PartCode, a.ItemName, a.CustomerPartNo from (SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo,a.MaterialCode FROM tbl_bomdt a INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode WHERE    a.PartCode LIKE '%fg%' and a.PartCode+a.MaterialCode  NOt in (SELECT Itemcode+MaterialCode FROM Tbl_UnitVsPartMapping))a where 1=1", "ItemCode", "a.PartCode", "a.ItemName", this, "where", "Item Code", "Item Name", "desc", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                       
                       
                        break;
                    ////case "MaterialCode":
                    ////    SW.SWComSearch("select distinct itemCode,ItemName,CustomerPartNo  from  Tbl_ItemHd  where 1=1 ", "MaterialCode", "Itemcode", "ItemName", this, "where", "Material Code", "Material Name", "Asc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                    ////    break;
                    //case "MaterialCode":
                    //    if (GrdUnitVsPart.CurrentRow == null) break;

                    //    string partCode = Convert.ToString(GrdUnitVsPart.CurrentRow.Cells[0].Value).Trim();
                    //    SW.SWComSearch(
                    //         "select a.MaterialCode, a.MaterialName, b.CustomerPartNo " +
                    //         "from tbl_bomdt a " +
                    //         "inner join Tbl_ItemHd b on a.MaterialCode = b.ItemCode " +
                    //         "where a.CategoryCode = 'cp' " +
                    //         "and a.PartCode = '" + partCode + "' " +
                    //         "and NOT EXISTS (" +
                    //             "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                    //             "WHERE c.ItemCode = a.PartCode " +
                    //             "AND c.MaterialCode = a.MaterialCode" +
                    //         ")",
                    //         "MaterialCode", "a.MaterialCode", "a.MaterialName",
                    //         this, "where", "Material Code", "Material Name", "desc",
                    //         "b.CustomerPartNo", "Customer PartNo",
                    //         "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "MaterialCode":
                        if (GrdUnitVsPart.CurrentRow == null) break;
                        string partCode = Convert.ToString(GrdUnitVsPart.CurrentRow.Cells[0].Value).Trim();
                        //SW.SWComSearch(
                        //    "SELECT DISTINCT a.MaterialCode, a.MaterialName, b.CustomerPartNo " +
                        //    "FROM tbl_bomdt a " +
                        //    "INNER JOIN Tbl_ItemHd b ON a.MaterialCode = b.ItemCode " +
                        //    "WHERE a.CategoryCode IN ('cp', 'rm') " +
                        //    "AND a.PartCode = '" + partCode + "' " +
                        //    "AND NOT EXISTS (" +
                        //        "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                        //        "WHERE c.MaterialCode = a.MaterialCode " +
                        //        "AND c.MaterialCode = a.PartCode" +        // ✅ Only added here
                        //    ") " +
                        //    "UNION " +
                        //    "SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo " +
                        //    "FROM tbl_bomdt a " +
                        //    "INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode " +
                        //    "WHERE a.PartCode = '" + partCode + "' " +
                        //    "AND NOT EXISTS (" +
                        //        "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                        //        "WHERE c.MaterialCode = a.PartCode" +      // ✅ Already existed, no change
                        //    ")",
                        //    "MaterialCode", "a.MaterialCode", "a.MaterialName",
                        //    this, "where", "Material Code", "Material Name", "desc",
                        //    "b.CustomerPartNo", "Customer PartNo",
                        //    "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch(
                             "SELECT DISTINCT a.MaterialCode, a.MaterialName, b.CustomerPartNo " +
                             "FROM tbl_bomdt a " +
                             "INNER JOIN Tbl_ItemHd b ON a.MaterialCode = b.ItemCode " +
                             "WHERE a.MaterialCode LIKE 'CP%' " +
                             "AND a.PartCode = '" + partCode + "' " +
                             "AND NOT EXISTS (" +
                                 "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                                 "WHERE c.MaterialCode = a.MaterialCode " +
                                 "AND c.Itemcode = a.PartCode" +
                             ") " +
                             "UNION " +
                             "SELECT DISTINCT a.PartCode, b.ItemName, b.CustomerPartNo " +
                             "FROM tbl_bomdt a " +
                             "INNER JOIN Tbl_ItemHd b ON a.PartCode = b.ItemCode " +
                             "WHERE a.PartCode = '" + partCode + "' " +
                             "AND NOT EXISTS (" +
                                 "SELECT 1 FROM Tbl_UnitVsPartMapping c " +
                                 "WHERE c.MaterialCode = a.PartCode " +
                                 "AND c.Itemcode = a.PartCode" +
                             ")",
                             "MaterialCode", "a.MaterialCode", "a.MaterialName",
                             this, "where", "Material Code", "Material Name", "desc",
                             "b.CustomerPartNo", "Customer PartNo",
                             "", "", "", "", "", "", "", "", "", 0, "");

                        break;
                    case "UnitCode1":
                        SW.SWComSearch("select distinct UnitCode,UnitName from Tbl_UnitVsPartMapping where 1=1", "UnitCode1", "UnitCode", "UnitName", this, "where", "Unit Code", "Unit Name", "desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "FGItemCode":
                        if (!string.IsNullOrWhiteSpace(textBox1.Text))
                        {
                            SW.SWComSearch(
                                "select distinct Itemcode, ItemName, FGCustomerPartNo " +
                                "from Tbl_UnitVsPartMapping " +
                                "where unitcode = '" + textBox1.Text + "'",
                                "FGItemCode", "Itemcode", "ItemName",
                                this, "where", "FGItem Code", "FGItem Name", "desc",
                                "FGCustomerPartNo", "FG CustomerPartNo",
                                "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch(
                                "select distinct Itemcode, ItemName, FGCustomerPartNo " +
                                "from Tbl_UnitVsPartMapping",
                                "FGItemCode", "Itemcode", "ItemName",
                                this, "where", "FGItem Code", "FGItem Name", "desc",
                                "FGCustomerPartNo", "FG CustomerPartNo",
                                "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "MaterialCode1":
                        if (!string.IsNullOrWhiteSpace(textBox1.Text) && !string.IsNullOrWhiteSpace(textBox4.Text))
                        {
                            SW.SWComSearch(
                                "select distinct MaterialCode, MaterialName, CustomerPartNo " +
                                "from Tbl_UnitVsPartMapping " +
                                "where unitcode = '" + textBox1.Text + "' " +
                                "and Itemcode = '" + textBox4.Text + "'",
                                "MaterialCode1", "MaterialCode", "MaterialName",
                                this, "where", "Material Code", "Material Name", "desc",
                                "CustomerPartNo", "Customer PartNo",
                                "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrWhiteSpace(textBox1.Text))
                        {
                            SW.SWComSearch(
                                "select distinct MaterialCode, MaterialName, CustomerPartNo " +
                                "from Tbl_UnitVsPartMapping " +
                                "where unitcode = '" + textBox1.Text + "'",
                                "MaterialCode1", "MaterialCode", "MaterialName",
                                this, "where", "Material Code", "Material Name", "desc",
                                "CustomerPartNo", "Customer PartNo",
                                "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch(
                                "select distinct MaterialCode, MaterialName, CustomerPartNo " +
                                "from Tbl_UnitVsPartMapping",
                                "MaterialCode1", "MaterialCode", "MaterialName",
                                this, "where", "Material Code", "Material Name", "desc",
                                "CustomerPartNo", "Customer PartNo",
                                "", "", "", "", "", "", "", "", "", 0, "");
                        }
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
                    case "UnitCode":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;
                    case "UnitCode1":
                        textBox1.Text = FrmView.listvar;
                        textBox2.Text = FrmView.ListSubVar;
                        break;
                    case "FGItemCode":
                        textBox4.Text = FrmView.listvar;
                        textBox3.Text = FrmView.ListSubVar;
                        break;
                    case "MaterialCode1":
                        textBox6.Text = FrmView.listvar;
                        textBox5.Text = FrmView.ListSubVar;
                        break;
                    case "ItemCode":
                        int RowCount = GrdUnitVsPart.RowCount;
                        if ((GrdUnitVsPart.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            //if (SW.SWGridCheckReapted(GrdUnitVsPart, FrmView.listvar, 0))
                            //{
                                RowCount = GrdUnitVsPart.RowCount;
                                GrdUnitVsPart.Rows.Add();
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                               
                        
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This FG ItemCode already Exist", SW.strCompanyName);
                            //}
                        }
                        else
                        {
                            //if (SW.SWGridCheckReapted(GrdUnitVsPart, FrmView.listvar, 0))
                            //{
                                GrdUnitVsPart.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdUnitVsPart.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdUnitVsPart.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                               
                            //}
                            //else
                            //{
                            //    MessageBox.Show("This FG ItemCode already Exist", SW.strCompanyName);
                            //}
                        }
                        break;
                    case "MaterialCode":
                         RowCount = GrdUnitVsPart.RowCount;
                        if ((GrdUnitVsPart.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdUnitVsPart, FrmView.listvar, 3))
                            {
                                RowCount = GrdUnitVsPart.RowCount;
                                GrdUnitVsPart.Rows.Add();

                                GrdUnitVsPart.Rows[RowCount - 1].Cells[3].Value = FrmView.listvar;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar;
                                GrdUnitVsPart.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;

                            }
                            else
                            {
                                MessageBox.Show("This MaterialCode already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdUnitVsPart, FrmView.listvar, 3))
                            {

                                GrdUnitVsPart.CurrentRow.Cells[3].Value = FrmView.listvar;
                                GrdUnitVsPart.CurrentRow.Cells[4].Value = FrmView.ListSubVar;
                                GrdUnitVsPart.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                            }
                            else
                            {
                                MessageBox.Show("This MaterialCode already Exist", SW.strCompanyName);
                            }
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

         private void BtnCan_Click(object sender, EventArgs e)
         {
             try
             {
                 if (MdlAuto.ModuleName == "Production")
                 {
                     SW.SetFunctionalrights("Production", "UnitVsPartMapping");
                 }

                 StrAction = "Cancel";
                 if (SW.SWCallSave(this, StrAction))
                 {
                     StrAction = "Cancel";
                     SW.SWFormButtonStatus(this, StrAction);
                     SW.SWCntrlsClear(this);
                     StrAction = "Save";
                     GrdUnitVsPart.Rows.Clear();
                 
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void UnitVsPartMapping_Load(object sender, EventArgs e)
         {
             SW.SWFormColor(this);
             SW.SWLabelColor(this);
             SW.SWGridColor(GrdUnitVsPart);
             SW.SWGridColor(GrdOperation);
             SW.SWRowHeaderNo(GrdUnitVsPart);
             SW.SWRowHeaderNo(GrdOperation);
          
         }

         private void GrdUnitVsPart_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
         {
             if (GrdUnitVsPart.CurrentCell.ColumnIndex == 0)
             {
                 if (TxtLocationCode.Text != "")
                 {
                     Callsearch("ItemCode");
                     FrmView FrmV = new FrmView(this, "UnitCode");
                     FrmV.Show(this);
                 }
                 else
                 {
                     MessageBox.Show("UnitCode Should Not Be Empty ", SW.strCompanyName);
                     return;
                 }
             }
             else if (GrdUnitVsPart.CurrentCell.ColumnIndex == 3)
             {
                 if (Convert.ToString(GrdUnitVsPart.CurrentRow.Cells[0].Value) != "")
                 {
                 Callsearch("MaterialCode");
                 FrmView FrmV = new FrmView(this, "UnitCode");
                 FrmV.Show(this);
                 }
                 else
                 {
                     MessageBox.Show("FG ItemCode Should Not Be Empty ", SW.strCompanyName);
                     return;
                     
                 }
             }
         }

         private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
         {
             try
             {
                 if (tabControl1.SelectedTab.Text == "Edit")
                 {
                     //SW.SWCntrlsClear(this);
                     //GrdUnitVsPart.Rows.Clear();
                     //StrAction = "Save";
                     FillGrid();
                     StrAction = "Cancel";
                     //if (MdlAuto.ModuleName == "Production")
                     //{
                     //    SW.SetFunctionalrights("Production", "UnitVsPartMapping");
                     //}

                     //SW.SWFormButtonStatus(this, "Cancel");
                    
                 }
                 else
                 {
                     if (StrAction == "Cancel")
                     {
                         SW.SWCntrlsClear(this);
                         GrdUnitVsPart.Rows.Clear();
                         StrAction = "Save";
                         BtnSubmit.Text = "&Submit";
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
         public void DisplayDtTable(string Type, string PartCode)
         {
             try
             {
                 GrdUnitVsPart.Rows.Clear();
                 DataSet DS = new DataSet();
                 DS = BL.UnitVsPartMapping1(Type, TxtLocationCode.Text, textBox4.Text, textBox6.Text);
                 int row = DS.Tables[0].Rows.Count;
                 if (row > 0)
                 {
                     for (int i = 0; i < row; i++)
                     {
                         GrdUnitVsPart.Rows.Add();
                         GrdUnitVsPart.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["Itemcode"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["FGCustomerPartNo"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["MaterialName"].ToString();
                         GrdUnitVsPart.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                         TxtLocationCode.Text = DS.Tables[0].Rows[i]["UnitCode"].ToString();
                         TxtLocationName.Text = DS.Tables[0].Rows[i]["UnitName"].ToString();

                     }
                 }
                 SW.SWRowHeaderNo(GrdUnitVsPart);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
         {

             try
             {
                 if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "")
                 {
                     if (GrdOperation.CurrentCell.ColumnIndex == 4)
                     {
                         //if (MdlAuto.ModuleName == "Production")
                         //{
                         //    SW.SetFunctionalrights("Production", "UnitVsPartMapping");
                         //}

                         //frmFlowProcess_Activated("", e);
                         StrAction = "Update";
                         BtnSubmit.Text = "&Update";
                         TxtLocationCode.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                         TxtLocationName.Text = Convert.ToString(GrdOperation.CurrentRow.Cells[1].Value);
                         DisplayDtTable("SelectDt", TxtLocationCode.Text);
                         tabControl1.SelectedTab = Add;
                        
                         GrdUnitVsPart.Focus();
                         SW.SWFormButtonStatus(this, "Update");
                         BtnSubmit.Enabled = false;
                     }
                     else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                     {
                         //if (MdlAuto.ModuleName == "Production")
                         //{
                         //    SW.SetFunctionalrights("Production", "Flow Process");
                         //}

                         //frmFlowProcess_Activated("", e);


                         if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                         {
                             String StrDeleteErrorResult;
                             DataTable DeleteDtData = new DataTable();
                             DeleteDtData = BL.UnitVsPartMapping2("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value),
                                 Convert.ToString(GrdOperation.CurrentRow.Cells[2].Value), Convert.ToString(GrdOperation.CurrentRow.Cells[3].Value));
                             StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                             if (StrDeleteErrorResult == "547")
                             {
                                 MessageBox.Show("Referance Key Error", SW.strCompanyName);
                             }
                             else if (StrDeleteErrorResult == "No Error")
                             {
                                 MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                 FillGrid();
                                 GrdUnitVsPart.Rows.Clear();
                                 SW.SWCntrlsClear(this);
                                 BtnSubmit.Text = "&Submit";
                                 StrAction = "Save";
                             }
                             else
                             {
                                 MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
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

         private void GrdUnitVsPart_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode == Keys.Enter)
                 {
                     e.SuppressKeyPress = true;
                     SW.SWGridLastColRowGen(GrdUnitVsPart, 0, 13);
                 }
                 if (e.KeyCode == Keys.F1)
                 {
                     if (GrdUnitVsPart.CurrentCell.ColumnIndex == 0)
                     {

                         Callsearch("ItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.Show(this);
                       
                     }
                     if (GrdUnitVsPart.CurrentCell.ColumnIndex == 3)
                     {

                         Callsearch("MaterialCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.Show(this);
                        
                     }
                 }
                 else if (e.KeyCode == Keys.F2)
                 {
                     string MatCode = GrdUnitVsPart.Rows[GrdUnitVsPart.CurrentRow.Index].Cells[1].ToString();
                     SW.STRowDelete(GrdUnitVsPart);
                  
                 }
                 else if (e.KeyCode == Keys.F3)
                 {
                     DataGridViewRow DataGrid = new DataGridViewRow();
                     GrdUnitVsPart.Rows.Insert(GrdUnitVsPart.CurrentRow.Index, DataGrid);
                 }
                 SW.SWRowHeaderNo(GrdUnitVsPart);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdUnitVsPart_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                 {
                     if (GrdUnitVsPart.CurrentCell.ColumnIndex == 0)
                     {

                         Callsearch("ItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.Show(this);

                     }

                     if (GrdUnitVsPart.CurrentCell.ColumnIndex == 3)
                     {
                         Callsearch("MaterialCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.Show(this);
                     }
                 }
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void GrdUnitVsPart_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
         {
             try
             {
                 SW.SWRowHeaderNo(GrdUnitVsPart);
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }  
         }

         private void textBox1_Enter(object sender, EventArgs e)
         {
             lblhelp.Visible = true;
         }

         private void textBox1_Leave(object sender, EventArgs e)
         {
             lblhelp.Visible = false;
         }

         private void textBox1_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode != Keys.Escape)
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("UnitCode1");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.ShowDialog(this);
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

         private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("UnitCode1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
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

         private void textBox1_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("UnitCode1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                 FrmV.ShowDialog(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }

         }

         private void textBox1_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 GrdOperation.Rows.Clear();
                 if (textBox1.Text != "")
                 {
                     DataTable Dt = new DataTable();
                     Dt = BL.UnitVsPartMapping2("SelectHd", textBox1.Text, textBox4.Text, textBox6.Text);
                     int row = Dt.Rows.Count;
                     if (row > 0)
                     {
                         for (int i = 0; i < row; i++)
                         {
                             GrdOperation.Rows.Add();
                             GrdOperation.Rows[i].Cells[0].Value = Dt.Rows[i]["UnitCode"].ToString();
                             GrdOperation.Rows[i].Cells[1].Value = Dt.Rows[i]["UnitName"].ToString();
                             GrdOperation.Rows[i].Cells[2].Value = Dt.Rows[i]["Itemcode"].ToString();
                             GrdOperation.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialCode"].ToString();
                   
                         }
                      
                     }
                     SW.SWRowHeaderNo(GrdOperation);
                 }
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
                 textBox1.Clear();
                 textBox2.Clear();
                 textBox3.Clear();
                 textBox4.Clear();
                 textBox5.Clear();
                 textBox6.Clear();
                 FillGrid1();
                 textBox1.Focus();
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }
         }
         private void FillGrid1()
         {
             try
             {
                 GrdOperation.Rows.Clear();
                 DataTable Dt = new DataTable();
                 Dt = BL.UnitVsPartMapping2("FillShow", TxtLocationCode.Text, textBox4.Text, textBox6.Text);
                 if (Dt.Rows.Count > 0)
                 {
                     for (int i = 0; i < Dt.Rows.Count; i++)
                     {
                         GrdOperation.Rows.Add();
                         GrdOperation.Rows[i].Cells[0].Value = Dt.Rows[i]["UnitCode"].ToString();
                         GrdOperation.Rows[i].Cells[1].Value = Dt.Rows[i]["UnitName"].ToString();
                         GrdOperation.Rows[i].Cells[2].Value = Dt.Rows[i]["Itemcode"].ToString();
                         GrdOperation.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialCode"].ToString();
                     }
                  }
                 SW.SWRowHeaderNo(GrdOperation);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void textBox4_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("FGItemCode");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                 FrmV.ShowDialog(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void textBox4_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode != Keys.Escape)
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("FGItemCode");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.ShowDialog(this);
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

         private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("FGItemCode");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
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

         private void textBox6_DoubleClick(object sender, EventArgs e)
         {
             try
             {
                 Callsearch("MaterialCode1");
                 SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                 FrmV.ShowDialog(this);
             }
             catch (Exception ex)
             {
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void textBox6_KeyDown(object sender, KeyEventArgs e)
         {
             try
             {
                 if (e.KeyCode != Keys.Escape)
                 {
                     int keyCode = (int)Keys.F1;
                     if ((int)e.KeyCode == keyCode)
                     {
                         Callsearch("MaterialCode1");
                         SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
                         FrmV.ShowDialog(this);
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

         private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
         {
             try
             {
                 if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                 {
                     Callsearch("MaterialCode1");
                     SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "UnitCode");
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

         private void button1_Click(object sender, EventArgs e)
         {
             FillGrid();
         }

         private void textBox4_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 GrdOperation.Rows.Clear();
                 if (textBox1.Text != "")
                 {
                     DataTable Dt = new DataTable();
                     Dt = BL.UnitVsPartMapping2("Get", textBox1.Text, textBox4.Text, textBox6.Text);

                     int row = Dt.Rows.Count;
                     if (row > 0)
                     {
                         for (int i = 0; i < row; i++)
                         {
                             GrdOperation.Rows.Add();
                             GrdOperation.Rows[i].Cells[0].Value = Dt.Rows[i]["UnitCode"].ToString();
                             GrdOperation.Rows[i].Cells[1].Value = Dt.Rows[i]["UnitName"].ToString();
                             GrdOperation.Rows[i].Cells[2].Value = Dt.Rows[i]["Itemcode"].ToString();
                             GrdOperation.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialCode"].ToString();

                         }

                     }
                     SW.SWRowHeaderNo(GrdOperation);
                 }
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }
         }

         private void textBox6_TextChanged(object sender, EventArgs e)
         {
             try
             {
                 GrdOperation.Rows.Clear();
                 if (textBox1.Text != "")
                 {
                     DataTable Dt = new DataTable();
                     Dt = BL.UnitVsPartMapping2("Get", textBox1.Text, textBox4.Text, textBox6.Text);

                     int row = Dt.Rows.Count;
                     if (row > 0)
                     {
                         for (int i = 0; i < row; i++)
                         {
                             GrdOperation.Rows.Add();
                             GrdOperation.Rows[i].Cells[0].Value = Dt.Rows[i]["UnitCode"].ToString();
                             GrdOperation.Rows[i].Cells[1].Value = Dt.Rows[i]["UnitName"].ToString();
                             GrdOperation.Rows[i].Cells[2].Value = Dt.Rows[i]["Itemcode"].ToString();
                             GrdOperation.Rows[i].Cells[3].Value = Dt.Rows[i]["MaterialCode"].ToString();

                         }

                     }
                     SW.SWRowHeaderNo(GrdOperation);
                 }
             }
             catch (Exception ex)
             {
                 System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                 System.Diagnostics.StackFrame sf = st.GetFrame(0);
                 MessageBox.Show(ex.Message.ToString());
             }
         }
        
    }
}
