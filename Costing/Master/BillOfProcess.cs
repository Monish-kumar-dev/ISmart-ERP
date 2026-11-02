using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Data.SqlClient;
using C1.Win.C1FlexGrid;

namespace SWOT_MFG
{
    public partial class BillOfProcess : Form
    {
        Blayer BL = new Blayer();
        BusinessRule BR = new BusinessRule();
        SWOTCommon SW = new SWOTCommon();
        String StrAction, ErrorResult;

        DataTable Dt1 = new DataTable();
        DataTable Dt2 = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataRow DRow6 = null;

        public BillOfProcess()
        {
            InitializeComponent();
        }
        protected void RevNo()
        {
            DataTable DS = new DataTable();
            DataTable DS1 = new DataTable();
            DataTable DS2 = new DataTable();
            DS = BL.insertBillofprocess("No", "", "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
            if (DS.Rows.Count > 0)
            {
                if (DS.Rows[0][0].ToString() != "")
                {
                    int RevNo = Convert.ToInt32(DS.Rows[0][0].ToString()) + 1;
                    Txtrevno.Text = RevNo.ToString();
                }
                else
                {
                    Txtrevno.Text = "1";
                }
            }
            else
            {
                Txtrevno.Text = "1";
            }
            Txtrevdate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
        }

        private void BillOfProcess_Load(object sender, EventArgs e)
        {
            try
            {

                SW.SetFunctionalrights("Costing", "Bill of Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DtData6.Columns.Add(new DataColumn("Revno", typeof(string)));
                DtData6.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Productnumber", typeof(string)));
                DtData6.Columns.Add(new DataColumn("OperationCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("OperationName", typeof(string)));
                DtData6.Columns.Add(new DataColumn("offval", typeof(string)));
                DtData6.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData6.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("MachineName", typeof(string)));
                DtData6.Columns.Add(new DataColumn("unitrate", typeof(string)));
                DtData6.Columns.Add(new DataColumn("LabourCost", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Sno", typeof(int)));

                

                RevNo();
                FillGrid();
                SW.SWGridColor(GridBillProcess);
                SW.SWRowHeaderNo(GridBillProcess);

                SW.SWGridColor(GrdBill);
                SW.SWRowHeaderNo(GrdBill);

                SW.SWGridColor(GrdProcess);
                SW.SWRowHeaderNo(GrdProcess);

                tabControl1.TabPages.Remove(Report);
                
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
                Txtrevdate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(Txtrevdate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    Txtrevdate.Text = "";
                    MessageBox.Show("Rev Date Should be Within the Accounting Year");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProductno__DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("BatchLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProductno_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtProductno_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("BatchLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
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

        private void TxtProductno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("BatchLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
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

        private void TxtProductno_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = false;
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
                    //case "GoodsReceiptNote(Supplier)":                      
                    //        SW.SWComSearch("select distinct GrnNo,SupplierCode,SupplierName from Tbl_SupGrnHd where Accyear='"+ SWOT_MFG.MdlAuto.StrAccYear +"' ", "GoodsReceiptNote(Supplier)", "GrnNo", "SupplierCode", this, "where", "Goods Receipt No", "Supplier Code", "Asc", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");                       
                    //    break;

                    case "BatchLocation":
                        SW.SWComSearch("select distinct a.ItemCode,b.ItemName from Tbl_FlowProcessdt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode and a.ItemCode not in(select distinct ProductNo  from Tbl_BillofprocessHT)", "BatchLocation", "a.ItemCode", "b.ItemName",this, "where", "Item Code", "Item Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Operation":
                        SW.SWComSearch("select DISTINCT OperationCode,OperationName from tbl_Operation", "Operation", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Machine":
                        SW.SWComSearch("selecT MachineCode,MachineName  from Tbl_Machinehd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "UOM":
                        SW.SWComSearch("select DISTINCT UomCode,UomName from Tbl_Uom", "UOM", "UomCode", "UomName", this, "", "Uom Code", "Uom Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "RevNo":
                        SW.SWComSearch("select distinct RevNo,RevDate, ProductNo,ProductName from  Tbl_BillofprocessHT", "RevNo", "RevNo", "RevDate", this, "", "Rev No", "Rev Date", "Desc", "ProductNo", "Product No", "ProductName", "Product Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ReNo":
                        SW.SWComSearch("select distinct RevNo,RevDate, ProductNo,ProductName from  Tbl_BillofprocessHT", "ReNo", "RevNo", "RevDate", this, "", "Rev No", "Rev Date", "Desc", "ProductNo", "Product No", "ProductName", "Product Name", "", "", "", "", "", "", "", 0, "");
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


                    case "BatchLocation":
                        TxtProductno.Text = FrmView.listvar;
                        Txtproductname.Text = FrmView.ListSubVar;
                        TxtProdfamilycode.Text = "";
                        Txtprodfamilyname.Text = "";
                        DisplayDtTable1(TxtProductno.Text);

                        break;

                        
                    case "Operation":
                        int RowCount = GrdProcess.RowCount;
                        if ((GrdProcess.CurrentCell.RowIndex + 1) == RowCount)
                         {
                             if (SW.SWGridCheckReapted(GrdProcess, FrmView.listvar, 0))
                             {
                                 RowCount = GrdProcess.RowCount;
                                 GrdProcess.Rows.Add();
                                 GrdProcess.Rows[RowCount - 1].Cells["OpCode"].Value = FrmView.listvar;
                                 GrdProcess.Rows[RowCount - 1].Cells["OpName"].Value = FrmView.ListSubVar;
                                 GrdProcess.Rows[RowCount - 1].Cells["Offvalue"].Selected = true;
                                 GrdProcess.CurrentCell = GrdProcess.Rows[RowCount - 1].Cells["Offvalue"];
                             }
                             else
                             {
                                 MessageBox.Show("This Operation Already Exists", SW.strCompanyName);
                             }
                         }
                         else
                         {
                             if (SW.SWGridCheckReapted(GrdProcess, FrmView.listvar, 0))
                             {
                                 GrdProcess.CurrentRow.Cells["OpCode"].Value = FrmView.listvar;
                                 GrdProcess.CurrentRow.Cells["OpName"].Value = FrmView.ListSubVar;
                                 GrdProcess.CurrentRow.Cells["Offvalue"].Selected = true;
                                 GrdProcess.CurrentCell = GrdProcess.CurrentRow.Cells["Offvalue"];
                             }
                             else
                             {
                                 MessageBox.Show("This Operation Already Exists", SW.strCompanyName);
                             }
                         }
                        break;
                      
                    case "Machine":

                  
                        int RowCount1 = GrdProcess.RowCount;
                        if ((GrdProcess.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                               RowCount1 = GrdProcess.RowCount;
                                GrdProcess.Rows.Add();
                                GrdProcess.Rows[RowCount1 - 1].Cells["MachineCode"].Value = FrmView.listvar;
                                GrdProcess.Rows[RowCount1 - 1].Cells["MachineName"].Value = FrmView.ListSubVar;
                                GrdProcess.Rows[RowCount1 - 1].Cells["UnitRate"].Selected = true;
                                GrdProcess.CurrentCell = GrdProcess.Rows[RowCount1 - 1].Cells["UnitRate"];
                            
                        }
                        else
                        {
                               GrdProcess.CurrentRow.Cells["MachineCode"].Value = FrmView.listvar;
                                GrdProcess.CurrentRow.Cells["MachineName"].Value = FrmView.ListSubVar;
                                GrdProcess.CurrentRow.Cells["UnitRate"].Selected = true;
                                GrdProcess.CurrentCell = GrdProcess.CurrentRow.Cells["UnitRate"];
                           
                        }
                        break;


                    case "UOM":


                        int RowCount2 = GrdProcess.RowCount;
                        if ((GrdProcess.CurrentCell.RowIndex + 1) == RowCount2)
                        {
                                RowCount2 = GrdProcess.RowCount;
                                GrdProcess.Rows.Add();
                                GrdProcess.Rows[RowCount2 - 1].Cells["UOM"].Value = FrmView.listvar;
                                GrdProcess.Rows[RowCount2 - 1].Cells["MachineCode"].Selected = true;
                                GrdProcess.CurrentCell = GrdProcess.Rows[RowCount2 - 1].Cells["MachineCode"];
                           
                        }
                        else
                        {
                                GrdProcess.CurrentRow.Cells["UOM"].Value = FrmView.listvar;
                                GrdProcess.CurrentRow.Cells["MachineCode"].Selected = true;
                                GrdProcess.CurrentCell = GrdProcess.CurrentRow.Cells["MachineCode"];
                           
                        }
                        break;


                    case "RevNo":
                        TxtsRevNo.Text = FrmView.listvar;
                    break;

                    case "ReNo":
                    TxtRbill.Text = FrmView.listvar;
                    break;
                     


                }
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
                }

                if (SW.ValidateForm(this))
                {
                if (SW.SWGridValidate(GrdBill))
                {

                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
                        SW.SWFormButtonStatus(this, StrAction);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GrdBill.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        FillGrid();
                        RevNo();
                        BtnSubmit.Enabled = true;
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
        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            DataTable DS1 = new DataTable();
            DataTable DS2 = new DataTable();
            if (MdlAuto.StrUserName ==null)
            {
                DS = BL.insertBillofprocess("S", "", "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
            }
            else
            {
                DS = BL.insertBillofprocess("S", "", "", "", "", "", "", DS1, DS2,MdlAuto.StrUserName, 1, 1, "");
            }
            GridBillProcess.DataSource = DS;
            //int row = DS.Tables[0].Rows.Count;
            //if (row>0)
            //{
            //   for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
            //    }
            //}
        }
        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "I";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "U";
                    InsertTable(FlagType);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                RevNo();

            }
            DataTable DtInsert = new DataTable();
            DataTable InsertDt = new DataTable();
            DataTable DtData = new DataTable();

            DataRow DRow1 = null;
            DtData.Columns.Add(new DataColumn("RevNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("offval", typeof(string)));
            DtData.Columns.Add(new DataColumn("LabourCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SNo", typeof(int)));
            //DRow1["RevNo"] = Convert.ToString(TxtLocationCode.Text + "" + Txtrevno.Text + '/' + TxtAccYear.Text);
            for (int i = 0; i < GrdBill.RowCount - 1; i++)
            {
                DRow1 = DtData.NewRow();
                DRow1["RevNo"] = Convert.ToString(Txtrevno.Text);
                DRow1["ProductNo"] = Convert.ToString(TxtProductno.Text);
                DRow1["PartNo"] = Convert.ToString(GrdBill.Rows[i].Cells["PartNo"].Value);
                DRow1["PartName"] = Convert.ToString(GrdBill.Rows[i].Cells["PartName"].Value);
                DRow1["offval"] = "0";
                DRow1["LabourCost"] = Convert.ToDouble(GrdBill.Rows[i].Cells["Costt"].Value);
                DRow1["Remarks"] = Convert.ToString(GrdBill.Rows[i].Cells["Remarks"].Value);
                DRow1["SNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow1);
                DtAllocate1 = DtData;
            }

            DtAllocate1 = DtData;
            DtAllocate2 = DtData6;
            DtInsert = BL.insertBillofprocess(FlagType, Txtrevno.Text, Txtrevdate.Text, TxtProductno.Text, Txtproductname.Text, TxtProdfamilycode.Text, Txtprodfamilyname.Text, DtAllocate1, DtAllocate2, "SWOT", 1, 1, Txttotal.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Rev No" + " " + Convert.ToString(Txtrevno.Text) + " " + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DataTableClear();

                GrdBill.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                SW.SetFunctionalrights("Costing", "Bill of Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //SW.SWFormButtonStatus(this, "Save");

                //  FillGrid();


            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        public void DisplayHeaderTable(String RevNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DataTable DS1 = new DataTable();
                DataTable DS2 = new DataTable();
                DS = BL.insertBillofprocess("SE", RevNo, "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
                if (DS.Rows.Count > 0)
                {
                   

                    Txtrevno.Text = DS.Rows[0]["RevNo"].ToString();
                    if (Convert.ToString(DS.Rows[0]["RevDate"]) == "")
                    {
                        Txtrevdate.Text = "";
                    }
                    else
                    {
                        Txtrevdate.Text = Convert.ToDateTime(DS.Rows[0]["RevDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtProductno.Text = DS.Rows[0]["ProductNo"].ToString();
                    Txtproductname.Text = DS.Rows[0]["ProductName"].ToString();
                    TxtProdfamilycode.Text = DS.Rows[0]["ProdFamilyCode"].ToString();
                    Txtprodfamilyname.Text = DS.Rows[0]["ProdFamilyName"].ToString();
                    Txttotal.Text = DS.Rows[0]["TotalCost"].ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable1(String ProductNo)
        {
            try
            {
                GrdBill.Rows.Clear();
                DataTable DS = new DataTable();
                DataTable DS1 = new DataTable();
                DataTable DS2 = new DataTable();
                DS=BL.insertBillofprocess("Part", "", "", TxtProductno.Text, "", "", "", DS1, DS2, "SWOT", 1, 1, "");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdBill.Rows.Add();
                        GrdBill.Rows[i].Cells[0].Value = DS.Rows[i]["Itemcode"].ToString();
                        GrdBill.Rows[i].Cells[1].Value = DS.Rows[i]["Itemname"].ToString();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable(String ProductNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DataTable DS1 = new DataTable();
                DataTable DS2 = new DataTable();
                GrdBill.Rows.Clear();
                DS = BL.insertBillofprocess("S1",ProductNo, "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdBill.Rows.Add();
                        GrdBill.Rows[i].Cells["PartNo"].Value = DS.Rows[i]["PartNo"].ToString();
                        GrdBill.Rows[i].Cells["PartName"].Value = DS.Rows[i]["PartName"].ToString();
                        //GrdBill.Rows[i].Cells[].Value = DS.Rows[i]["offval"].ToString();
                        GrdBill.Rows[i].Cells["Costt"].Value = DS.Rows[i]["Cost"].ToString();
                        GrdBill.Rows[i].Cells["Remarks"].Value = DS.Rows[i]["Remarks"].ToString();
                    }
                }
                CalculateTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DisplayDtinner(String RevNo)
        {

            DataTable DS1 = new DataTable();
            DataTable DS2 = new DataTable();
  
               if (MdlAuto.StrUserName ==null)
               {

                   DtData6 = BL.insertBillofprocess("SelectInner", RevNo, "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
               }
            else
            {
                DtData6 = BL.insertBillofprocess("SelectInner", RevNo, "", "", "", "", "", DS1, DS2, MdlAuto.StrUserName, 1, 1, "");
            }
        }


        private void DataTableClear()
        {
            DtData6.Rows.Clear();
           
           
        }
        private void Btncancel_Click_1(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {

                    StrAction = "Cancel";
                    //  SW.SWFormButtonStatus(this, StrAction);
                    GrdBill.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    SW.SetFunctionalrights("Costing", "Bill of Process");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DataTableClear();
                    // FillGrid();
                    RevNo();
                    GrdBill.Rows.Clear();
                    BtnSubmit.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridBillProcess_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value) != "" || Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value) != null)
                {
                    if (GridBillProcess.CurrentCell.ColumnIndex == 0)
                    {

                        SW.SetFunctionalrights("Costing", "Bill of Process");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        Txtrevno.Text = Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value);
                        DisplayHeaderTable(Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value));
                        DisplayDtTable(Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value));
                        DisplayDtinner(Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value));
                        tabControl1.SelectedTab = Add;
                        //SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;

                    }
                    else if (GridBillProcess.CurrentCell.ColumnIndex == 1)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Costing", "Bill of Process");
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            //DeleteDtData = BL.SupGrnDelete("Delete", Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value), "", "", "", "", "", "");
                           // DeleteDtData = BL.insertBillofprocess("D",Txtrevno.Text, Txtrevdate.Text, TxtProductno.Text, "", 1, 1);
                       
                            DataTable DS1 = new DataTable();
                            DataTable DS2 = new DataTable();
                            DeleteDtData = BL.insertBillofprocess("D", Convert.ToString(GridBillProcess.CurrentRow.Cells["REVN"].Value), "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                FillGrid();
                                TxtsRevNo.Clear();
                                StrAction = "Submit";
                                BtnSubmit.Text = "&Submit";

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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            GroupBox.Visible = false;
            GroupBox.BringToFront();
            GrdBill.Visible = true;
            GrdBill.BringToFront();
        }

        private void GrdBill_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdBill.CurrentRow.Cells[0].Value != null)
                {
                    if (GrdBill.CurrentRow.Cells[0].Value.ToString() != "")
                    {

                        if ((GrdBill.CurrentCell.ColumnIndex == 2))
                        {
                            GroupBox.Visible = true;
                            GroupBox.BringToFront();
                            GrdBill.Visible = false;
                            GrdBill.SendToBack();
                            string PartNo = Convert.ToString(GrdBill.CurrentRow.Cells[0].Value);
                            if (ChkInnerDataSubCon(DtData6, "DtData6", Txtrevno.Text, PartNo) == true)
                            {
                                FillInnerGrid(DtData6, "DtData6");
                            }
                            else
                            {
                                GrdProcess.Rows.Clear();
                               DataTable DS2 = new DataTable();
                               DataTable DS3 = new DataTable();
                               DataTable DS4 = new DataTable();
                               
                               DS2= BL.insertBillofprocess("SelectOperation", "", "", PartNo, "", "", "", DS3, DS4, "SWOT", 1, 1, "");
                                int row = DS2.Rows.Count;
                                if (row > 0)
                                {
                                    for (int i = 0; i < row; i++)
                                    {
                                        GrdProcess.Rows.Add();
                                        GrdProcess.Rows[i].Cells[0].Value = DS2.Rows[i]["OpCode"].ToString();
                                        GrdProcess.Rows[i].Cells[1].Value = DS2.Rows[i]["OperationName"].ToString();
                                        GrdProcess.Rows[i].Cells[2].Value = "Nos";
                                        GrdProcess.Rows[i].Cells[5].Value = "0";
                                        GrdProcess.Rows[i].Cells[6].Value = "0";
                                        GrdProcess.Rows[i].Cells[7].Value = "0";

                                    }
                                }
                            
                            }

                        }
                    }
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString(), SW.strCompanyName);
            }
        }

        private void FillInnerGrid(DataTable DataTab2, String st)
        {
            try
            {
                int a = 0;
               
                if (Convert.ToString(GrdBill.CurrentRow.Cells[a].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData6")
                    {
                        GrdProcess.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData6.Rows[inti]["Revno"].ToString() == Txtrevno.Text) && (DtData6.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdBill.CurrentRow.Cells[0].Value)))
                            {
                                GrdProcess.Rows.Add();
                                GrdProcess.Rows[intr].Cells["OpCode"].Value = DataTab2.Rows[inti]["OperationCode"].ToString();
                                GrdProcess.Rows[intr].Cells["OpName"].Value = DataTab2.Rows[inti]["OperationName"].ToString();
                                GrdProcess.Rows[intr].Cells["Offvalue"].Value = DataTab2.Rows[inti]["offval"].ToString();
                                GrdProcess.Rows[intr].Cells["UOM"].Value = DataTab2.Rows[inti]["UOM"].ToString();
                                GrdProcess.Rows[intr].Cells["MachineCode"].Value = DataTab2.Rows[inti]["MachineCode"].ToString();
                                GrdProcess.Rows[intr].Cells["Machinename"].Value = DataTab2.Rows[inti]["MachineName"].ToString();
                                GrdProcess.Rows[intr].Cells["UnitRate"].Value = DataTab2.Rows[inti]["unitrate"].ToString();
                                GrdProcess.Rows[intr].Cells["Cost"].Value = DataTab2.Rows[inti]["LabourCost"].ToString();

                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdProcess);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private bool ChkInnerDataSubCon(DataTable DataTab, String st, string Revno, string PartNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdBill.CurrentRow.Cells[0].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData6")
                {
                    GrdProcess.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData6.Rows[inti]["RevNo"].ToString() == Revno) & (DtData6.Rows[inti]["PartNo"].ToString() == PartNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {
            ReadPoTable();

            GroupBox.Visible = false;
            GroupBox.BringToFront();
            GrdBill.Visible = true;
            GrdBill.BringToFront();
            if (DtData6.Rows.Count > 0)
            {
                InnerTotal(DtData6);
            }
            CalculateTotal();
        }
        public void ReadPoTable()
        {
            InnerDataDelSchedule(DtData6);
            for (int i = 0; i < GrdProcess.RowCount - 1; i++)
            {
               DRow6 = DtData6.NewRow();
                DRow6["Revno"] = Convert.ToString(Txtrevno.Text);
                DRow6["PartNo"] = Convert.ToString(GrdBill.CurrentRow.Cells["PartNo"].Value);
                DRow6["PartName"] = Convert.ToString(GrdBill.CurrentRow.Cells["PartName"].Value);
                DRow6["Productnumber"] = Convert.ToString(TxtProductno.Text);
                DRow6["OperationCode"] = Convert.ToString(GrdProcess.Rows[i].Cells["OpCode"].Value);
                DRow6["OperationName"] = Convert.ToString(GrdProcess.Rows[i].Cells["OpName"].Value);
                DRow6["offval"] = Convert.ToDouble(GrdProcess.Rows[i].Cells["Offvalue"].Value);
                DRow6["UOM"] = Convert.ToString(GrdProcess.Rows[i].Cells["UOM"].Value);
                DRow6["MachineCode"] = Convert.ToString(GrdProcess.Rows[i].Cells["MachineCode"].Value);
                DRow6["MachineName"] = Convert.ToString(GrdProcess.Rows[i].Cells["Machinename"].Value);
                DRow6["unitrate"] = Convert.ToString(GrdProcess.Rows[i].Cells["UnitRate"].Value);
                DRow6["LabourCost"] = Convert.ToDouble(GrdProcess.Rows[i].Cells["Cost"].Value);
                DRow6["Sno"] = Convert.ToInt16(i + 1);
                DtData6.Rows.Add(DRow6);
                DtAllocate2 = DtData6;
            }
        }



        private void InnerDataDelSchedule(DataTable DT1)
        {
            try
            {
                string RevNo = Convert.ToString(Txtrevno.Text);
                string PartNo = Convert.ToString(GrdBill.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData6.Rows[j - 1]["RevNo"].ToString() == RevNo) && (DtData6.Rows[j - 1]["PartNo"].ToString() == PartNo))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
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

        private void GrdBill_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
              
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdBill.RowCount > 1)
                    {
                        SW.STRowDelete(GrdBill);
                    }
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdBill.Rows.Insert(GrdBill.CurrentRow.Index, DataGrid);
                }
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBill, 0, 13);
                }

                SW.SWRowHeaderNo(GrdBill);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdBill_KeyPress(object sender, KeyPressEventArgs e)
        {
          
        }

        private void GrdBill_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBill);
        }

        private void GrdBill_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBill);
        }

        private void GrdProcess_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                if (GrdProcess.CurrentCell.ColumnIndex == 0)
                {

                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                    FrmV.Show(this);
                }
                else if (GrdProcess.CurrentCell.ColumnIndex == 4)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                    FrmV.Show(this);
                }
                else if (GrdProcess.CurrentCell.ColumnIndex == 3)
                {
                    Callsearch("UOM");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                    FrmV.Show(this);
                }



            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProcess_KeyDown(object sender, KeyEventArgs e)
        {

            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdProcess.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdProcess, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdProcess.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                        FrmV.Show(this);
                    }
                    else if (GrdProcess.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                        FrmV.Show(this);
                    }
                    else if (GrdProcess.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdProcess);
                }
                SW.SWRowHeaderNo(GrdProcess);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProcess_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdProcess.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                        
                    else if (GrdProcess.CurrentCell.ColumnIndex == 4)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                        FrmV.Show(this);
                    }
                    else if (GrdProcess.CurrentCell.ColumnIndex == 3)
                    {
                        Callsearch("UOM");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                        FrmV.Show(this);
                    }
                }
            }





            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProcess_Enter(object sender, EventArgs e)
        {

        }

        private void GrdProcess_Leave(object sender, EventArgs e)
        {

        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {

            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {

                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    //  SW.SWFormButtonStatus(this, "Cancel");

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        RevNo();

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

        private void button1_Click(object sender, EventArgs e)
        {
            TxtsRevNo.Clear();
            FillGrid();
        }

        private void TxtsRevNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                    Callsearch("RevNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                    FrmV.Show(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsRevNo_Enter(object sender, EventArgs e)
        {
            label9.Visible = true;
        }

        private void TxtsRevNo_Leave(object sender, EventArgs e)
        {
            label9.Visible = false;
        }

        private void TxtsRevNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {

                        Callsearch("RevNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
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

        private void TxtsRevNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {

                    Callsearch("RevNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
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

        private void TxtsRevNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtsRevNo.Text != "")
            {
                DataTable DS = new DataTable();

                DataTable DS1 = new DataTable();
                DataTable DS2 = new DataTable();
                if (MdlAuto.StrUserName ==null)
                {
                    DS = BL.insertBillofprocess("TextChanged", TxtsRevNo.Text, "", "", "", "", "", DS1, DS2, "SWOT", 1, 1, "");
                }
                else
                {
                    DS = BL.insertBillofprocess("TextChanged", TxtsRevNo.Text, "", "", "", "", "", DS1, DS2, MdlAuto.StrUserName, 1, 1, "");
                }
                GridBillProcess.DataSource = DS;
               
            }
        }

        private void GridBillProcess_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridBillProcess);
        }

        private void GridBillProcess_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridBillProcess);
        }

        private void CalculateTotal()
        {

            Double totrevqty;
            Double RecQty;
            totrevqty = 0;

            for (int i = 0; i < GrdBill.Rows.Count - 1; i++)
            {
                if (GrdBill.Rows[i].Cells["Costt"].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdBill.Rows[i].Cells["Costt"].Value)))
                    {
                        RecQty = Convert.ToDouble(GrdBill.Rows[i].Cells["Costt"].Value);
                        totrevqty = totrevqty + Convert.ToDouble(RecQty);
                    }
                }
            }

            Txttotal.Text = Math.Round(totrevqty, 2).ToString();




        }

        private void GrdBill_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
              CalculateTotal();
        }

        private void InnerTotal(DataTable DT1)
        {
            try
            {
                string RevNo = Convert.ToString(Txtrevno.Text);
                string PartNo = Convert.ToString(GrdBill.CurrentRow.Cells["PartNo"].Value);
                int j = 0;
                Double Total = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData6.Rows[j - 1]["Revno"].ToString() == RevNo) && (DtData6.Rows[j - 1]["PartNo"].ToString() == PartNo))
                        {
                            Total = Total + Convert.ToDouble(DtData6.Rows[j - 1]["LabourCost"].ToString());
                        }
                        j -= 1;
                    }
                }

                GrdBill.CurrentRow.Cells["Costt"].Value =Total;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void CalculateInner()
        {

            Double totrevqty;
            Double RecQty;
            Double TotalQty;


            
                if (GrdProcess.CurrentRow.Cells["OpCode"].Value != null)
                {
                   
                    if(GrdProcess.CurrentRow.Cells["Offvalue"].Value == null)
                    {
                        totrevqty=0.00;
                    }
                    else
                    {
                     totrevqty=Convert.ToDouble(GrdProcess.CurrentRow.Cells["Offvalue"].Value);
                    }
                    if(GrdProcess.CurrentRow.Cells["UnitRate"].Value == null)
                    {
                    
                    RecQty=0.00;
                    }
                    else
                    {
                        RecQty=Convert.ToDouble(GrdProcess.CurrentRow.Cells["UnitRate"].Value);
                    }
                
                   GrdProcess.CurrentRow.Cells["Cost"].Value=RecQty*totrevqty;
                      
                    }
                }

        private void GrdProcess_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdProcess.CurrentCell.ColumnIndex == 4  || GrdProcess.CurrentCell.ColumnIndex == 5 || GrdProcess.CurrentCell.ColumnIndex == 6)
            {
                CalculateInner();
            }
        }

        private void TxtProductno_TextChanged(object sender, EventArgs e)
        {

        }

     
       

        private void txtAccountCode_Leave(object sender, EventArgs e)
        {

        }

        private void TxtRbill_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ReNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
            FrmV.ShowDialog(this);
        }

        private void BtnProcess_Click_1(object sender, EventArgs e)
        {
            Grdnew.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.insertBillofprocess("BillProcess", TxtRbill.Text, "", "", "", "", "", new DataTable(), new DataTable(), "", 1, 3, "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    Grdnew.Rows.Add();
                    Grdnew[i, 1] = dt.Rows[i - 1]["RevNo"].ToString();
                    Grdnew[i, 2] = Convert.ToDateTime(dt.Rows[i - 1]["RevDate"]).ToString("dd/MM/yyyy");
                    Grdnew[i, 3] = dt.Rows[i - 1]["ProductNo"].ToString();
                    Grdnew[i, 4] = dt.Rows[i - 1]["ProductName"].ToString();
                    Grdnew[i, 5] = dt.Rows[i - 1]["ProdFamilyCode"].ToString();
                    Grdnew[i, 6] = dt.Rows[i - 1]["ProdFamilyName"].ToString();
                    Grdnew[i, 7] = dt.Rows[i - 1]["PartNo"].ToString();
                    Grdnew[i, 8] = dt.Rows[i - 1]["PartName"].ToString();
                    Grdnew[i, 9] = dt.Rows[i - 1]["offval"].ToString();
                    Grdnew[i, 10] = dt.Rows[i - 1]["Cost"].ToString();
                    Grdnew[i, 11] = dt.Rows[i - 1]["Remarks"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(Grdnew);
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtRbill.Clear();
            Grdnew.Rows.Count = 1;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                Grdnew.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void TxtRbill_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ReNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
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

        private void TxtRbill_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ReNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BillofProcess");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtRbill_Enter(object sender, EventArgs e)
        {
            Help.Visible = true;
        }

        private void TxtRbill_Leave(object sender, EventArgs e)
        {
            Help.Visible = false;
        }

        private void GrdProcess_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
            


    }


}


