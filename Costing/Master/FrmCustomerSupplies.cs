using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Security;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Linq;
using System.Diagnostics;
using System.IO;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;



namespace SWOT_MFG
{
    public partial class FrmCustomerSupplies : Form
    {
        SWOTCommon SW = new SWOTCommon();
        SWOTCommonNew SW1 = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        DataTable DtData = new DataTable();
        DataTable Dt1 = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        String UplodeFile = "";
        string FileExtension = "";
        string DrawingPath = "";
        SaveFileDialog sfd = new SaveFileDialog();
        public FrmCustomerSupplies()
        {
            InitializeComponent();
        }

        private void FrmCustomerSupplies_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdCustSupplies);
            SW.SWRowHeaderNo(GrdEditCusSup);
            SW.SWGridColor(GrdCustSupplies);
            SW.SWGridColor(GrdEditCusSup);
            SW.SWGridColor(GrdUpload);
            SW.SWRowHeaderNo(GrdUpload); 
            StrAction = "Save";
            BtnSubmit.Text = "&Submit";
            //SW.SWFormButtonStatus(this, "Save");
            CodeGen();
            TxtUyear.Text = DateTime.Now.Year.ToString();
        }

        private void TblCtrlPrdFamilyMaster_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlPrdFamilyMaster.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    //SW.SWFormButtonStatus(this, "Cancel");
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        //GrdCaliEnt.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                    }
                }
                TxtUyear.Text = DateTime.Now.Year.ToString();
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
            try
            {
                GrdEditCusSup.Rows.Clear();
                DataTable Dtbank = new DataTable();
                dt = BL.Insertcustomersupplies("Fill", Dtbank, TxtSLNO.Text, CmbMon.Text,
                           Txtyear.Text, txtRemarks.Text, txtAvgQty.Text, CmbMon.SelectedIndex.ToString(), TxtCustCode.Text, txtCustName.Text,
                           "", 1, 1);


                int row = dt.Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    GrdEditCusSup.Rows.Add();
                    GrdEditCusSup.Rows[i].Cells[0].Value = dt.Rows[i]["Sno"].ToString();
                    GrdEditCusSup.Rows[i].Cells[1].Value = dt.Rows[i]["schmonth"].ToString();
                    GrdEditCusSup.Rows[i].Cells[2].Value = dt.Rows[i]["schyear"].ToString();
                    GrdEditCusSup.Rows[i].Cells[3].Value = dt.Rows[i]["customercode"].ToString();
                    GrdEditCusSup.Rows[i].Cells[4].Value = dt.Rows[i]["customername"].ToString();

                }
                SW.SWRowHeaderNo(GrdEditCusSup);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void CodeGen()
        {


            if (BtnSubmit.Text == "&Submit")
            {
                DataTable Dtank = new DataTable();
                Dtank = BL.Insertcustomersupplies("No", Dtank, TxtSLNO.Text, CmbMon.Text,
                           Txtyear.Text, txtRemarks.Text, txtAvgQty.Text, CmbMon.SelectedIndex.ToString(),
                           TxtCustCode.Text, txtCustName.Text,
                           "", 1, 1);
                if (Dtank.Rows.Count > 0)
                {
                    if (Dtank.Rows[0][0].ToString() != "")
                    {
                        int RevNo = Convert.ToInt32(Dtank.Rows[0][0].ToString()) + 1;
                        TxtSLNO.Text = RevNo.ToString();

                    }
                    else
                    {
                        TxtSLNO.Text = "1";
                    }
                }
                else
                {
                    TxtSLNO.Text = "1";
                }
                Txtyear.Text = DateTime.Now.Year.ToString();
                TxtUyear.Text = DateTime.Now.Year.ToString();
            }


        }

        private void GrdCustSupplies_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCustSupplies);
        }

        private void GrdCustSupplies_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdCustSupplies);
        }

        private void GrdCustSupplies_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            calculateAvg();
        }

        private void btnProcess_Click(object sender, EventArgs e)
        {
            if (CmbMon.Text != "" && Txtyear.Text!="")
            {
                DataTable db = new DataTable();
                GrdCustSupplies.Rows.Clear();
                dt = BL.fnSelectSchProduct(TxtCustCode.Text, CmbMon.Text, Txtyear.Text,"Process");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdCustSupplies.Rows.Add();
                        GrdCustSupplies.Rows[i].Cells[0].Value = dt.Rows[i]["PartCode"].ToString();
                        GrdCustSupplies.Rows[i].Cells[1].Value = dt.Rows[i]["PartName"].ToString();
                        GrdCustSupplies.Rows[i].Cells[2].Value = dt.Rows[i]["customercode"].ToString();
                        GrdCustSupplies.Rows[i].Cells[3].Value = dt.Rows[i]["customerName"].ToString();
                        GrdCustSupplies.Rows[i].Cells[4].Value = dt.Rows[i]["Qty"].ToString();
                        GrdCustSupplies.Rows[i].Cells[6].Value = dt.Rows[i]["Uom"].ToString();

                    }
                    SW.SWRowHeaderNo(GrdCustSupplies);
                }
            }
            else
            {
                MessageBox.Show("Sales Month Should not empty");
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

                if (SW.SWGridValidate(GrdCustSupplies))
                {
                    if (SW.ValidateForm(this))
                    {
                        //if (SW.SWGridValidate(GrdWork))
                        //{
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            //Codegen();

                        }
                        //}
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
        public void ChangeRecord(String StrAction)
        {
            String StrFlagtype = "";
            if (StrAction == "Save")
            {
                StrFlagtype = "Insert";
                InsertWorkCenter(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertWorkCenter(StrFlagtype);
            }
        }

        private void Btncancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                CmbMon.SelectedIndex = -1;
                GrdCustSupplies.Rows.Clear();
                DtData.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                CodeGen();
                CmbMon.Enabled = true;

            }
        }

        private void InsertWorkCenter(String Type)
        {
            if (SW.ChkRepeatDataThree("Tbl_CustomersuppliesHD", "schmonth", CmbMon.Text, "schyear", Txtyear.Text, "customercode", TxtCustCode.Text) == false)
            {
                MessageBox.Show("Customercode alredy exist for this month and Year");
                return;
            }

            DataTable AllocateTbl = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("Slno", typeof(string)));
            DtData.Columns.Add(new DataColumn("productnumber", typeof(string)));
            DtData.Columns.Add(new DataColumn("productname", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustName", typeof(string)));
            DtData.Columns.Add(new DataColumn("suppliedqty", typeof(string)));
            DtData.Columns.Add(new DataColumn("forecastqty", typeof(string)));
            DtData.Columns.Add(new DataColumn("uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("priority", typeof(string)));
            DtData.Columns.Add(new DataColumn("snos", typeof(string)));
            for (int i = 0; i < GrdCustSupplies.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();

                DRow["Slno"] = TxtSLNO.Text;
                DRow["productnumber"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[0].Value);
                DRow["productname"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[1].Value);
                DRow["CustCode"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[2].Value);
                DRow["CustName"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[3].Value);
                DRow["suppliedqty"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[4].Value);
                DRow["forecastqty"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[5].Value);
                DRow["uom"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[6].Value);
                DRow["priority"] = Convert.ToString(GrdCustSupplies.Rows[i].Cells[7].Value);
                DRow["snos"] = Convert.ToInt16(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            if (BtnSubmit.Text == "&Submit")
            {
                DtInsert = BL.Insertcustomersupplies("I", DtAllocate, TxtSLNO.Text, CmbMon.Text,
                        Txtyear.Text, txtRemarks.Text, txtAvgQty.Text, CmbMon.SelectedIndex.ToString(),
                        TxtCustCode.Text, txtCustName.Text, "", 1, 1);

            }
            else if (BtnSubmit.Text == "&Update")
            {
                DtInsert = BL.Insertcustomersupplies("U", DtAllocate, TxtSLNO.Text, CmbMon.Text,
                        Txtyear.Text, txtRemarks.Text, txtAvgQty.Text, CmbMon.SelectedIndex.ToString(),
                        TxtCustCode.Text, txtCustName.Text, "", 1, 1);
            }
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                StrAction = "Save";
                CmbMon.Enabled = true;
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                // SW.SWFormButtonStatus(this, "Save");
                CmbMon.SelectedIndex = -1;
                GrdCustSupplies.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData.Rows.Clear();
                FillGrid();
                CodeGen();
                BtnSubmit.Enabled = true;
                CmbMon.Enabled = true;
            }
        }

        private void Txtsearch_TextChanged(object sender, EventArgs e)
        {
            GrdEditCusSup.Rows.Clear();
            DataTable ds1 = new DataTable();
            DataTable Selectdt1 = new DataTable();
            ds1 = BL.Insertcustomersupplies("S1", Selectdt1, Txtsearch.Text, "", "", "", "", "", "", "", "", 1, 1);
            int row = ds1.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdEditCusSup.Rows.Add();
                    GrdEditCusSup.Rows[i].Cells[0].Value = ds1.Rows[i]["Sno"].ToString();
                    GrdEditCusSup.Rows[i].Cells[1].Value = ds1.Rows[i]["schmonth"].ToString();
                    GrdEditCusSup.Rows[i].Cells[2].Value = ds1.Rows[i]["schyear"].ToString();
                    GrdEditCusSup.Rows[i].Cells[3].Value = ds1.Rows[i]["customercode"].ToString();
                    GrdEditCusSup.Rows[i].Cells[4].Value = ds1.Rows[i]["customername"].ToString();
                }
                SW.SWRowHeaderNo(GrdEditCusSup);
            }
        }

        private void Txtsearch_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditGroup");
            FrmView FrmV = new FrmView(this, "CustSupply");
            FrmV.Show(this);
        }

        private void Txtsearch_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditGroup");
                FrmView FrmV = new FrmView(this, "CustSupply");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void Txtsearch_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustSupply");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtCustCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Customer");
                FrmView FrmV = new FrmView(this, "CustSupply");
                FrmV.Show(this);
            }
        }

        private void TxtCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustSupply");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtCustCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Customer");
                    FrmView FrmV = new FrmView(this, "CustSupply");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
        }

        private void GrdCustSupplies_DoubleClick(object sender, EventArgs e)
        {

            if (GrdCustSupplies.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Product");
                FrmView FrmV = new FrmView(this, "CustSupply");
                FrmV.Show(this);
            }
        }

        private void GrdCustSupplies_KeyDown(object sender, KeyEventArgs e)
        {
            if (GrdCustSupplies.CurrentCell.ColumnIndex == 0)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Product");
                    FrmView FrmV = new FrmView(this, "CustSupply");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                if (Convert.ToString(GrdCustSupplies.CurrentRow.Cells[0].Value) != "")
                {
                    SW.SWGridLastColRowGen(GrdCustSupplies, 0, 13);
                }
                else
                {
                    e.SuppressKeyPress = true;
                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                DataGridViewRow DataGrid = new DataGridViewRow();
                GrdCustSupplies.Rows.Insert(GrdCustSupplies.CurrentRow.Index, DataGrid);
            }
            else if (e.KeyCode == Keys.F2)
            {
                SW.STRowDelete(GrdCustSupplies);
            }
            SW.SWRowHeaderNo(GrdCustSupplies);

        }

        private void GrdCustSupplies_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdCustSupplies.CurrentCell.ColumnIndex == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Product");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustSupply");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "EditGroup":
                        SW.SWComSearch("Select distinct sno,Schmonth,schyear,Customercode,customername from Tbl_customersuppliesHD where 1=1 ", "EditGroup", "sno", "Schmonth", this, "where", "Sl No", "Schedule Month", "Desc", "schyear", "Schedule Year", "Customercode", "Customer Code", "customername", "Customer Name", "", "", "", "", "", 0, "");
                        break;
                    case "REditGroup":
                        SW.SWComSearch("Select distinct sno,Schmonth,schyear,Customercode,customername from Tbl_customersuppliesHD where 1=1 ", "REditGroup", "sno", "Schmonth", this, "where", "Sl No", "Schedule Month", "Desc", "schyear", "Schedule Year", "Customercode", "Customer Code", "customername", "Customer Name", "", "", "", "", "", 0, "");
                        break;

                    case "Customer":
                        SW.SWComSearch("Select distinct Customercode,customername from Tbl_CustomerHT where 1=1 ", "Customer", "Customercode", "customername", this, "where", "Customer Code", "Customer Name", "Desc", "", " ", "", " ", "", " ", "", "", "", "", "", 0, "");
                        break;

                    case "Product":
                        SW.SWComSearch("select distinct ProductNo,ProductName,a.Customercode,b.customername,a.Uom from Tbl_ProductDetailsHd a, Tbl_CustomerHT b where a.Customercode=b.Customercode and a.Customercode='" + TxtCustCode.Text + "' ", "Product", "a.ProductNo", "a.ProductName", this, "where", "Product Code", "Product Name", "Desc", "a.Customercode", "Customer Code", "b.customername", "Customer Name", "a.Uom", "UOM", "", "", "", "", "", 0, "");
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

                    case "EditGroup":

                        Txtsearch.Text = FrmView.listvar;
                        break;
                    case "REditGroup":

                        Txtsearch1.Text = FrmView.listvar;
                        break;
                    case "Customer":
                        TxtCustCode.Text = FrmView.listvar;
                        txtCustName.Text = FrmView.ListSubVar;
                        break;

                    case "Product":

                        int RowCount = GrdCustSupplies.RowCount;
                        if ((GrdCustSupplies.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdCustSupplies, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                RowCount = GrdCustSupplies.RowCount;
                                GrdCustSupplies.Rows.Add();
                                GrdCustSupplies.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;

                            }
                            else
                            {
                                MessageBox.Show("This  Product Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdCustSupplies, FrmView.listvar, FrmView.ListSubVar1, 0, 2))
                            {
                                GrdCustSupplies.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                GrdCustSupplies.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar3;
                            }
                            else
                            {
                                MessageBox.Show("This  Product Already Exist", SW.strCompanyName);
                            }
                        }
                        break;

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void calculateAvg()
        {
            if (GrdCustSupplies.Rows.Count > 0)
            {
                double Suppqty = 0;
                for (int i = 0; i < GrdCustSupplies.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdCustSupplies.Rows[i].Cells[4].Value) == "" || Convert.ToString(GrdCustSupplies.Rows[i].Cells[4].Value) == "null")
                    {
                        GrdCustSupplies.Rows[i].Cells[4].Value = "0.00";
                    }
                    Suppqty = Suppqty + Convert.ToDouble(GrdCustSupplies.Rows[i].Cells[4].Value);

                }

                int k = GrdCustSupplies.Rows.Count - 1;
                Suppqty = Suppqty / k;

                txtAvgQty.Text = Convert.ToString(Suppqty);
            }

        }

        private void GrdCustSupplies_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            calculateAvg();
        }

        private void GrdEditCusSup_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdEditCusSup.CurrentCell.ColumnIndex == 5)
                    {
                        //FrmCaliEntry_Activated("", e);
                        StrAction = "Update";
                        TxtSLNO.Text = Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value);
                        BtnSubmit.Text = "&Update";
                        CmbMon.Enabled = false;
                        DisplayHdTable(Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value), "SelectDt");
                        TblCtrlPrdFamilyMaster.SelectedTab = Add;

                    }
                    else if (GrdEditCusSup.CurrentCell.ColumnIndex == 6)
                    {
                        StrAction = "Delete";
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            ///DeleteDtData = BL.Insertcustomersupplies("D", DtAllocate, Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value), "", "", "", "", "", "", "", "", 1, 1);
                            DeleteDtData = BL.fnSelectSchProduct(Convert.ToString(GrdEditCusSup.CurrentRow.Cells[0].Value),CmbMon.Text, Txtyear.Text, "Delete"); 
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                                FillGrid();
                            }
                            else
                            {
                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                            }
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
        public void DisplayDtTable(String group, String FlagType)
        {
            try
            {
                GrdCustSupplies.Rows.Clear();
                DataTable ds = new DataTable();
                DataTable Selectdt = new DataTable();
                ds = BL.Insertcustomersupplies("S2", Selectdt, group, "", "", "", "", "", "", "", "", 1, 1);
                int row = ds.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdCustSupplies.Rows.Add();
                        GrdCustSupplies.Rows[i].Cells[0].Value = ds.Rows[i]["productnumber"].ToString();
                        GrdCustSupplies.Rows[i].Cells[1].Value = ds.Rows[i]["productname"].ToString();
                        GrdCustSupplies.Rows[i].Cells[2].Value = ds.Rows[i]["CustCode"].ToString();
                        GrdCustSupplies.Rows[i].Cells[3].Value = ds.Rows[i]["CustName"].ToString();
                        GrdCustSupplies.Rows[i].Cells[4].Value = ds.Rows[i]["suppliedqty"].ToString();
                        GrdCustSupplies.Rows[i].Cells[5].Value = ds.Rows[i]["forecastqty"].ToString();
                        GrdCustSupplies.Rows[i].Cells[6].Value = ds.Rows[i]["Uom"].ToString();
                        GrdCustSupplies.Rows[i].Cells[7].Value = ds.Rows[i]["priority"].ToString();
                        calculateAvg();
                    }
                    SW.SWRowHeaderNo(GrdCustSupplies);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHdTable(String group, String FlagType)
        {
            DataTable ds1 = new DataTable();
            DataTable Selectdt1 = new DataTable();
            ds1 = BL.Insertcustomersupplies("S1", Selectdt1, group, "", "", "", "", "", "", "", "", 1, 1);
            int row = ds1.Rows.Count;
            if (row > 0)
            {
                Txtyear.Text = ds1.Rows[0]["schyear"].ToString();
                txtAvgQty.Text = ds1.Rows[0]["Averageqty"].ToString();
                TxtCustCode.Text = ds1.Rows[0]["customercode"].ToString();
                txtCustName.Text = ds1.Rows[0]["customername"].ToString();
                CmbMon.Text = ds1.Rows[0]["schmonth"].ToString();
                txtRemarks.Text = ds1.Rows[0]["Remarks"].ToString();
            }
        }

        private void Btnshowall_Click(object sender, EventArgs e)
        {
            Txtsearch.Clear();
            FillGrid();
            //Txtsearch.Clear();
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            try
            {
                TxtUyear.Text = DateTime.Now.Year.ToString();
                if (CmbUMon.Text == "")
                {
                    MessageBox.Show("Choose The Month");
                    return;
                }
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;

                    String filename = DialogResult.ToString();
                    var excelApp = new Excel.Application();
                    excelApp.Visible = true;
                    txtfileuploadDt.Text = file;
                    excelApp.Workbooks.Open(txtfileuploadDt.Text);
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

        private void BtnUpload_Click(object sender, EventArgs e)
        {

            if (txtfileuploadDt.Text != "")
            {
                string Ext = System.IO.Path.GetExtension(txtfileuploadDt.Text);
                if (Ext == ".xls" || Ext == ".xlsx")
                {

                    String Path = Convert.ToString(txtfileuploadDt.Text);
                    string item = Convert.ToString(CmbUMon.Text + '-' + TxtUyear.Text);
                    FileCopy(Path, item);
                    FillGridFromExcelSheet(Path, Ext, "yes");
                    txtfileuploadDt.Text = Convert.ToString(UplodeFile);
                    MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                }
                else
                {
                    MessageBox.Show("Please upload valid Excel File");
                    GrdUpload.DataSource = null;
                }
            }
            else
            {
                MessageBox.Show("Please upload Excel File");
                GrdUpload.DataSource = null;
                //GrdUpload.DataBind();
            }
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Upload Documents\\" + fileName + "." + sps.Last();
                    string File = Path.GetFileName(ExsitFile);

                    if (File == fileName + "." + sps.Last())
                    {
                        try
                        {
                            System.IO.File.Delete(ExsitFile);
                        }
                        catch (IOException iox)
                        {
                            Console.WriteLine(iox.Message);
                        }
                    }
                    System.IO.File.Copy(sourceFile, destFile, true);
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void FillGridFromExcelSheet(string FilePath, string ext, string isHader)
        {
            GrdUpload.Visible = true;
            GrdUpload.DataSource = null;

            string connectionString = "";
            if (ext == ".xls")
            {   //For Excel 97-03
                connectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            else if (ext == ".xlsx")
            {    //For Excel 07 and greater
                connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source={0};Extended Properties='Excel 8.0;HDR={1}'";
            }
            connectionString = String.Format(connectionString, FilePath, isHader);
            OleDbConnection conn = new OleDbConnection(connectionString);
            OleDbCommand cmd = new OleDbCommand();
            OleDbDataAdapter dataAdapter = new OleDbDataAdapter();
            DataTable dt = new DataTable();
            cmd.Connection = conn;
            //Fetch 1st Sheet Name
            conn.Open();
            DataTable dtSchema;
            dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
            string ExcelSheetName = dtSchema.Rows[0]["TABLE_NAME"].ToString();
            conn.Close();
            //Read all data of fetched Sheet to a Data Table
            conn.Open();
            cmd.CommandText = "SELECT * From [" + ExcelSheetName + "]";
            dataAdapter.SelectCommand = cmd;
            dataAdapter.Fill(dt);
            conn.Close();
            DataView dv = new DataView(dt);
            dv.RowFilter = "SILN_PROD_ID<>''";
        
            //Bind Sheet Data to GridView
            //gvImportdata.Caption = Path.GetFileName(FilePath);
           // GrdUpload.DataSource = dv;
            GrdUpload.DataSource = dv;
            // GrdUpload.DataBind();
        }
        private void BtnSave_Click(object sender, EventArgs e)
        {
            DataTable dtUploadDT = new DataTable();
            DataRow Dr = null;
            dtUploadDT.Columns.Add(new DataColumn("CustCode", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("CustName", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("ProductNo", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("ProductName", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("Branch", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("SeqNo", typeof(string)));
            dtUploadDT.Columns.Add(new DataColumn("InvQty", typeof(string)));
            for (int i = 0; i < GrdUpload.RowCount - 1; i++)
            {
                Dr = dtUploadDT.NewRow();
                Dr["CustCode"] = Convert.ToString(GrdUpload.Rows[i].Cells[0].Value);
                Dr["CustName"] = Convert.ToString(GrdUpload.Rows[i].Cells[1].Value);
                Dr["ProductNo"] = Convert.ToString(GrdUpload.Rows[i].Cells[2].Value);
                Dr["ProductName"] = Convert.ToString(GrdUpload.Rows[i].Cells[3].Value);
                Dr["Branch"] = Convert.ToString(GrdUpload.Rows[i].Cells[4].Value);
                Dr["SeqNo"] = Convert.ToString(GrdUpload.Rows[i].Cells[5].Value);
                Dr["InvQty"] = Convert.ToString(GrdUpload.Rows[i].Cells[6].Value);
                dtUploadDT.Rows.Add(Dr);
                DtAllocate = dtUploadDT;
            }

            if (dtUploadDT.Rows.Count > 0)
            {
                //DataTable Dtbank = new DataTable();
                //Dtbank = BL.UploadCustomerSupplies("UploadCustomerSupply", dtUploadDT, "", CmbUMon.Text, TxtUyear.Text);
                //ErrorResult = BL.checkErrorinDatatable(Dtbank);
                //if (ErrorResult == "No Error" || ErrorResult == "No Records")
                //{

                //    MessageBox.Show("" + Dtbank.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                //    StrAction = "Save";
                //    CmbUMon.Enabled = true;
                //    CmbUMon.SelectedIndex = -1;
                //    dtUploadDT.Rows.Clear();
                //    GrdUpload.DataSource = null;
                //    SW.SWCntrlsClear(this);
                //    GrdUpload.Visible = false;
                //    FillGrid();
                //    CodeGen();
                //    BtnSubmit.Enabled = true;


                //}
            }

        }

        private void GrdUpload_RowsAdded(object sender, System.Windows.Forms.DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdUpload);
        }

        private void GrdUpload_RowsRemoved(object sender, System.Windows.Forms.DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdUpload);
        }

        private void BtnDownload_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                String Path3 = System.IO.Path.GetDirectoryName(Application.ExecutablePath) + "\\Excel\\CustomerSupplies.xls";
                string Extension = System.IO.Path.GetExtension(Path3);
                System.IO.File.Copy(Path3, sfd.FileName + Extension);
                MessageBox.Show("File Downloaded Successfully", SW.strCompanyName);

            }


        }

        private void Refresh_Click(object sender, EventArgs e)
        {

        }

        private void Process_Click(object sender, EventArgs e)
        {

        }

        private void Export_Click(object sender, EventArgs e)
        {

        }

        private void Txtsearch1_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("REditGroup");
            FrmView FrmV = new FrmView(this, "CustSupply");
            FrmV.Show(this);
        }

        private void Txtsearch1_KeyDown(object sender, System.Windows.Forms.KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("REditGroup");
                FrmView FrmV = new FrmView(this, "CustSupply");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
                e.Handled = true;
            }
        }

        private void Txtsearch1_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("REditGroup");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "CustSupply");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void Txtsearch1_Enter(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void Txtsearch1_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void Refresh_Click_1(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            Txtsearch1.Clear();
        }

        private void Export_Click_1(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();
            sfd.Filter = "Excel (*.xls)|*.xls";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                c1FlexGrid1.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }

        private void Process_Click_1(object sender, EventArgs e)
        {
            c1FlexGrid1.Rows.Count = 1;
            DataTable dt = new DataTable();
            DataTable dtL1 = new DataTable();
            DataTable dtL2 = new DataTable();
            int j = 0;
            dt = BL.InsertBOM("CustSuppliesProcess", dtL1, Txtsearch1.Text, "", "", "", "",
                   "", "", "", "", "", "", "0",
                   "", "", 1, 1);
            if (dt.Rows.Count > 0)
            {
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    c1FlexGrid1.Rows.Add();
                    c1FlexGrid1[i, 1] = dt.Rows[i - 1]["Sno"].ToString();
                    c1FlexGrid1[i, 2] = dt.Rows[i - 1]["schmonth"].ToString();
                    c1FlexGrid1[i, 3] = dt.Rows[i - 1]["schyear"].ToString();
                    c1FlexGrid1[i, 4] = dt.Rows[i - 1]["productnumber"].ToString();
                    c1FlexGrid1[i, 5] = dt.Rows[i - 1]["productname"].ToString();
                    c1FlexGrid1[i, 6] = dt.Rows[i - 1]["CustCode"].ToString();
                    c1FlexGrid1[i, 7] = dt.Rows[i - 1]["CustName"].ToString();
                    c1FlexGrid1[i, 8] = dt.Rows[i - 1]["suppliedqty"].ToString();
                    c1FlexGrid1[i, 9] = dt.Rows[i - 1]["forecastqty"].ToString();
                    c1FlexGrid1[i, 10] = dt.Rows[i - 1]["Uom"].ToString();
                    c1FlexGrid1[i, 11] = dt.Rows[i - 1]["priority"].ToString();
                    c1FlexGrid1[i, 12] = dt.Rows[i - 1]["Remarks"].ToString();
                    c1FlexGrid1[i, 13] = dt.Rows[i - 1]["Averageqty"].ToString();
                    j++;
                }
                SW.SWRowHeaderNocomp(c1FlexGrid1);
            }
        }

        private void GrdUpload_CellContentClick(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void Txtyear_KeyPress(object sender, System.Windows.Forms.KeyPressEventArgs e)
        {
            SW.NumbersOnly(Txtyear.Text, e);
        }


    }
}
