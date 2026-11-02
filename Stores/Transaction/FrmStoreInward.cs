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
namespace SWOT_MFG
{
    public partial class FrmStoreInward : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable dt = new DataTable();
        int IncNo;
        DataTable DtAllocateSl = new DataTable();
        DataRow DRowSl=null;
        DataTable DtData1 = new DataTable();
        DataTable dtSl = new DataTable();
        DataTable DT1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtDataTool = new DataTable();
        DataTable DtAllocateTool = new DataTable();
        DataRow DRowTool = null;
        DataRow DRow1 = null;
        public FrmStoreInward()
        {
            InitializeComponent();
        }

        private void FrmStoreInward_Load(object sender, EventArgs e)
        {
            SW.SWGridColor(GrdStoreInward);
            SW.SWRowHeaderNo(GrdStoreInward);
            SW.SWGridColor(GrdOperation);
            SW.SWRowHeaderNo(GrdOperation);
            SW.SWGridColor(GrdGrnSlMain);
            SW.SWRowHeaderNo(GrdGrnSlMain);
            DTP1.Value = DateTime.Now;
            SW.SetFunctionalrights("Stores", "Stores Inward");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtStkInwNo.ReadOnly = true;
           // FillGrid();
            TxtLocationCode.Focus();
            dtSl.Columns.Add(new DataColumn("MfgLocationCode", typeof(String)));
            dtSl.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            dtSl.Columns.Add(new DataColumn("InspectionNo", typeof(String)));
            dtSl.Columns.Add(new DataColumn("BatchNo", typeof(String)));
            dtSl.Columns.Add(new DataColumn("SerialNo", typeof(String)));
            dtSl.Columns.Add(new DataColumn("BSlNo", typeof(String)));
            dtSl.Columns.Add(new DataColumn("TotalAcceptedQty", typeof(String)));
            dtSl.Columns.Add(new DataColumn("TotalRejQty", typeof(String)));
            dtSl.Columns.Add(new DataColumn("StoreInwardNo", typeof(String)));
            dtSl.Columns.Add(new DataColumn("Accepted", typeof(String)));
            dtSl.Columns.Add(new DataColumn("SLNO", typeof(int)));
            dtSl.Columns.Add(new DataColumn("GrnNo", typeof(String)));
            dtSl.Columns.Add(new DataColumn("SlQty", typeof(int)));


            DtDataTool.Columns.Add(new DataColumn("StoreInwardNo", typeof(string)));
            DtDataTool.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtDataTool.Columns.Add(new DataColumn("Qty", typeof(String)));
            DtDataTool.Columns.Add(new DataColumn("SampleItem", typeof(String)));
            //DtData7.Columns.Add(new DataColumn("BarCode", typeof(String)));
            DtDataTool.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtDataTool.Columns.Add(new DataColumn("RowNo", typeof(int)));
            //DtDataTool.Columns.Add(new DataColumn("ItemCode", typeof(string)));


            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            CodeGen();
        }

        public void FillGrdStockInward()
        {
            GrdStoreInward.Rows.Clear();
            dt = BL.SelectStoreInward(TxtLocationCode.Text,MdlAuto.StrAccYear,"", "FillStoreInward");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdStoreInward.Rows.Add();
                    GrdStoreInward.Rows[i].Cells[0].Value = dt.Rows[i]["InspNo"].ToString();
                    GrdStoreInward.Rows[i].Cells[1].Value = dt.Rows[i]["GRNNo"].ToString();
                    GrdStoreInward.Rows[i].Cells[2].Value = dt.Rows[i]["PartyName"].ToString();
                    GrdStoreInward.Rows[i].Cells[3].Value = dt.Rows[i]["ItemCode"].ToString();
                    GrdStoreInward.Rows[i].Cells[4].Value = SW.SWGet_Name("CustomerPartNo", "ViwItemDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    GrdStoreInward.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                    if (dt.Rows[i]["InspNo"].ToString() == "" || dt.Rows[i]["InspNo"].ToString() == null)
                    {
                        GrdStoreInward.Rows[i].Cells[6].Value = SW.SWGet_NameThree("ReceivedQty", "Tbl_SupGrnDt", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value), "GRNNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value), "", "");
                    }
                    else
                    {
                        GrdStoreInward.Rows[i].Cells[6].Value = SW.SWGet_NameThree("AcceptedQty", "TBL_SuppINSPHD", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value), "InspNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value), "GRNNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value));
                    }
                    if (Convert.ToString(GrdStoreInward.Rows[i].Cells[6].Value) == "" || Convert.ToString(GrdStoreInward.Rows[i].Cells[6].Value) == "0.0" || string.IsNullOrEmpty( Convert.ToString(GrdStoreInward.Rows[i].Cells[6].Value)))
                    {
                        GrdStoreInward.Rows[i].Cells[6].Value = SW.SWGet_NameThree("AcceptedQty", "SalesReturnInspHd", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value), "InspNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value), "GRNNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value));
                    }
                    GrdStoreInward.Rows[i].Cells[7].Value = dt.Rows[i]["Qty"].ToString();                 // GrdStoreInward.Rows[i].Cells[7].Value = dt.Rows[i]["Qty"].ToString();
                    GrdStoreInward.Rows[i].Cells[8].Value = dt.Rows[i]["Qty"].ToString();
                    GrdStoreInward.Rows[i].Cells[9].Value = SW.SWGet_NameThree("AcceptedWgt", "TBL_SuppINSPHD", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value), "InspNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value), "GRNNo", Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value));
                    GrdStoreInward.Rows[i].Cells[10].Value = dt.Rows[i]["QtyWgt"].ToString();

                    string uom = SW.SWGet_Name("UOM", "tbl_itemhd", "itemcode", dt.Rows[i]["ItemCode"].ToString());
                    string puruom = SW.SWGet_Name("PurchaseUom", "tbl_itemhd", "itemcode", dt.Rows[i]["ItemCode"].ToString());

                    if (uom == puruom)
                    {
                        GrdStoreInward.Rows[i].Cells[11].Value = dt.Rows[i]["Qty"].ToString();
                    }

                    else
                    {
                           string ConversionWgt = SW.SWGet_Name("ConversionWgt", "Tbl_GrnSchedule", "grnno", dt.Rows[i]["GRNNo"].ToString());


                           GrdStoreInward.Rows[i].Cells[11].Value = ConversionWgt;
                    }

                    GrdStoreInward.Rows[i].Cells[12].Value = dt.Rows[i]["UOM"].ToString();
                     
                }
            }
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String FlagType = "";
                if (StrAction == "Save")
                {
                    FlagType = "Insert";
                    InsertTable(FlagType);
                }
                else if (StrAction == "Update")
                {
                    FlagType = "Update";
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
                CodeGenNew();
                if (ChkInnerQtyLinqStock() == false)
                {
                    return;
                }
            }
            DataTable DtData1 = new DataTable();
            DtData1.Rows.Clear();
            DtAllocate1.Rows.Clear();
            DataTable DtInsert = new DataTable();
            DtData1.Columns.Add(new DataColumn("StoreInwardNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("InspectionNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("GrnNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("VendorCode", typeof(String)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData1.Columns.Add(new DataColumn("InspQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("AccpQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("PndQty", typeof(double)));
            DtData1.Columns.Add(new DataColumn("InspQtyWgt", typeof(double)));
            DtData1.Columns.Add(new DataColumn("AccpQtyWgt", typeof(double)));
            DtData1.Columns.Add(new DataColumn("PndQtyWgt", typeof(double)));
            DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SLNo", typeof(int)));

            for (int i = 0; i < GrdStoreInward.RowCount - 1; i++)
            {
               if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value)>0)
               {

                   DRow1 = DtData1.NewRow();
                   DRow1["StoreInwardNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtStkInwNo.Text + '/' + TxtAccYear.Text);
                   DRow1["InspectionNo"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value);
                   DRow1["GrnNo"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value);
                   string a = Convert.ToString(GrdStoreInward.Rows[i].Cells[2].Value);
                   if (a.Contains("'"))
                   {
                       a = a.Replace("'", "''");
                       DRow1["VendorCode"] = SW.SWGet_Name("CustomerCode", "ViwAllVendors", "CustomerName", a);
                   }
                   else
                   {
                       DRow1["VendorCode"] = SW.SWGet_Name("CustomerCode", "ViwAllVendors", "CustomerName", Convert.ToString(GrdStoreInward.Rows[i].Cells[2].Value));
                   }
                   DRow1["ItemCode"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value);
                   DRow1["InspQty"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[6].Value);
                   DRow1["AccpQty"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value);
                   DRow1["PndQty"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value);
                   DRow1["InspQtyWgt"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[9].Value);
                   DRow1["AccpQtyWgt"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value);
                   DRow1["PndQtyWgt"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value);
                   DRow1["Uom"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[12].Value);
                   DRow1["Remarks"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[14].Value);
                   DRow1["SLNo"] = Convert.ToInt32(i + 1);
                   DtData1.Rows.Add(DRow1);
                   DtAllocate1 = DtData1;
               }
            }

            DtAllocate1 = DtData1;
            DtAllocateTool = DtDataTool;

            DtInsert = BL.StoreInward(Convert.ToString(TxtLocationCode.Text + "" + TxtStkInwNo.Text + "/" + TxtAccYear.Text), TxtStrInwDate.Text,
            TxtStkInwNo.Text.Substring(2,5), TxtAccYear.Text,
            SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TxtLocationCode.Text, DtAllocate1, DtAllocateSl, DtDataTool);//,DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Inward No" + " " + Convert.ToString(TxtStkInwNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                
                GrdStoreInward.Rows.Clear();
                GrdGrnSlMain.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData1.Rows.Clear();
                DtDataTool.Rows.Clear();
                Grdtool.Rows.Clear();
                dtSl.Rows.Clear();
                SW.SetFunctionalrights("Stores", "Stores Inward");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
              
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    if (string.IsNullOrEmpty(TxtAccYear.Text))
                    {
                        return;
                    }
                    IncNo = SW.SWGetMaxCode("Tbl_StoreInwardHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                    TxtStkInwNo.Text ="SI" + Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtStrInwDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtStrInwDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtStrInwDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                }
            }
        }


        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    if (string.IsNullOrEmpty(TxtAccYear.Text))
                    {
                        return;
                    }
                    IncNo = SW.SWGetMaxCode("Tbl_StoreInwardHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocationCode.Text);
                    TxtStkInwNo.Text = "SI" + Convert.ToString(string.Format("{0:D5}", IncNo));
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
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "StrInw":
                        SW.SWComSearch(" select distinct StoreInwardNo,InspectionNo,c.PartyName,a.ItemCode,b.ItemName,AccpQty,b.CustomerPartNo from Tbl_StoreInwarddt a Left Join ViwItemDetails b on  a.ItemCode = b.ItemCode Left Join  Tbl_VendorHd c On a.VendorCode=c.PartyCode  where  RIGHT(a.StoreInwardNo,9)='" + MdlAuto.StrAccYear + "'", "strInw", "StoreInwardNo", "InspectionNo", this, "Where", "Store InwardNo", "Inspection No", "Desc", "c.PartyName", "Vendor Name", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "AccpQty", "Accepted Qty", "b.CustomerPartNo", "Customer PartNo", "", 0, "");
                        break;

                    case "InnerPnd":
                        SW.SWComSearch("Select distinct MfgLocationCode,BatchNo,SerialNo,BSlNo from Tbl_SuppinspSl where ItemCode = '" + TxtSlItemCode.Text + "' and InspNo ='" + TxtSlInspNo.Text + "' and Accepted =1 and  serialno not in (select serialno  from Tbl_StoreInwrdSl where  ItemCode = '" + TxtSlItemCode.Text + "' and InspNo ='" + TxtSlInspNo.Text + "' and Accepted =1)", "InnerPnd", "MfgLocationCode", "BatchNo", this, "Where", "Mfg Code", "Batch No", "Desc", "SerialNo", "Serial No", "BSlNo", "BSlNo", "", "", "", "", "", "", "", 0, "");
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
                        FillGrdStockInward();
                        CodeGen();
                        break;

                    case "InnerPnd":
                        int RowCount = GrdGrnSlMain.RowCount;
                        if ((GrdGrnSlMain.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdGrnSlMain.RowCount;
                            GrdGrnSlMain.Rows.Add();
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[1].Selected = true;
                            GrdGrnSlMain.CurrentCell = GrdGrnSlMain.Rows[RowCount - 1].Cells[1];
                        }
                        else
                        {
                            GrdGrnSlMain.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdGrnSlMain.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdGrnSlMain.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdGrnSlMain.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdGrnSlMain.CurrentRow.Cells[1].Selected = true;
                            GrdGrnSlMain.CurrentCell = GrdGrnSlMain.CurrentRow.Cells[1];
                        }
                        break;

                    case "strInw":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                    FrmV.ShowDialog(this);
                    CodeGen();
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
                    CodeGen();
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
                    CodeGen();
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

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Location");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                            FrmV.ShowDialog(this);
                            //CodeGen();
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            e.Handled = true;
                        }
                    }
                    e.Handled = true;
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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        //CodeGen();
                    }
                    e.Handled = true;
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
               for (int i = 0; i < GrdStoreInward.RowCount - 1; i++)
            {
                
                if (Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value) != "")
                {
                    if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value))
                    {
                        MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value) + "'", SW.strCompanyName);
                        GrdStoreInward.Rows[i].Cells[8].Value = "";
                    }
                    //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) > Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value))
                    //{
                    //    MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value) + "'", SW.strCompanyName);
                    //    GrdStoreInward.Rows[i].Cells[11].Value = "";
                    //}
                }
                String PurchaseUom = "", Uom = "";
                Uom = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));
                PurchaseUom = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));

                if (Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value) != "" && Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > 0.00)
                {
                    if (Uom != PurchaseUom)
                    {
                        if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) != Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value))
                        {
                            MessageBox.Show("Recevied Qty Should Equal To  Pending Qty  '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value) + "'", SW.strCompanyName);
                            GrdStoreInward.Rows[i].Cells[8].Value = "";
                        }
                        if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) > 0.00)
                        {
                            //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) != Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value))
                            //{
                            //    MessageBox.Show("Recevied Qty Should Equal To  Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value) + "'", SW.strCompanyName);
                            //    GrdStoreInward.Rows[i].Cells[11].Value = "";
                            //}
                        }
                    }
                }
            }


                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {


                    FrmStoreInward_Activated("", e);

                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update Not Allowed", SW.strCompanyName);
                        return;
                    }



                    DataTable DtInc = new DataTable();
                    DataTable DtMaxInc = new DataTable();


                    DtInc = BL.SelectStoreInward(TxtLocationCode.Text,TxtLocationCode.Text+""+TxtStkInwNo.Text+"/"+TxtAccYear.Text, "", "IncNo");
                    DtMaxInc = BL.SelectStoreInward(TxtLocationCode.Text, TxtLocationCode.Text + "" + TxtStkInwNo.Text + "/" + TxtAccYear.Text, "", "MaxIncNo");
                    if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                    {
                        string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        if (VarInc != VarIncMax)
                        {
                            MessageBox.Show("Update not allow", CompanyName);
                            return;

                        }
                    }
                    
                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdStoreInward))
                    {

                        if (ChkReceivedQty() == false)
                        {
                            return;
                        }

                        if (ChkInnerSerialNo() == false)
                        {
                            return;
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                               
                                if (StrAction == "Save")
                                {
                                    if (ChkInnerQtyLinqStock() == false)
                                    {
                                        return;
                                    }
                                }

                        
                                ChangeRecord(StrAction);
                                SW.SWFormButtonStatus(this, StrAction);
                                StrAction = "Save";
                                BtnSubmit.Text = "&Submit";
                                GrdStoreInward.Rows.Clear();
                                Grdtool.Rows.Clear();
                                SW.SWCntrlsClear(this);
                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                CodeGen();
                                dtSl.Rows.Clear();
                                DT1.Rows.Clear();
                                GrdGrnSlMain.Rows.Clear();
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


        private bool ChkReceivedQty()
        {

            bool ChkQty = true;
            double PndQty=0,OldQty=0;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


            for (int i = 0; i < GrdStoreInward.RowCount - 1; i++)
            {
                if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > 0)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ItemCode"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value);
                    DTMain.Rows.Add(DRow1);
                }
            }

           
            if (DTMain.Rows.Count==0)
            {
                MessageBox.Show("Should Be Must Received Any One Inspection ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
            }
            DTMain.Rows.Clear();

            return ChkQty;
        }



        private bool ChkInnerSerialNo()
        {
                bool ChkSlQty = true;
                DataTable DTMain = new DataTable();
                DataRow DRow1;

                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
                DTMain.Columns.Add(new DataColumn("InspectionNo", typeof(string)));


                DTMain.Rows.Clear();
                for (int i = 0; i < GrdStoreInward.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > 0)
                    {

                        string SLApplicable = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));
                        if (SLApplicable.ToUpper() == "YES")
                        {
                            DRow1 = DTMain.NewRow();
                            DRow1["InspectionNo"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value);
                            DRow1["ItemCode"] = Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value);
                            DRow1["ReceivedQty"] = Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value);
                            DTMain.Rows.Add(DRow1);
                        }

                    }
                }


                if (DTMain.Rows.Count > 0)
                {
                    
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["InspectionNo"].ToString() != "" && DTMain.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, ChkSlQty) == false)
                            {
                                return false;
                            }

                        }
                         
                    }
                }

          
            return ChkSlQty;
        
        }


        private bool ChkInnerQtyLinq(DataTable DTMain, int i, bool ChkQty)
        {
            var Results = from row in DtAllocateSl.AsEnumerable()
                          
            where ((row.Field<string>("InspectionNo") == DTMain.Rows[i]["InspectionNo"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
            
            select row;
           
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtAllocateSl.AsEnumerable()
                              where ((row.Field<string>("InspectionNo") == DTMain.Rows[i]["InspectionNo"].ToString()) && (row.Field<string>("ItemCode") == DTMain.Rows[i]["ItemCode"].ToString()))
                              group row by new { InspectionNo = row.Field<string>("InspectionNo"), ItemCode = row.Field<string>("ItemCode") } into grp
                              select new
                              {
                                  InspectionNo = grp.Key.InspectionNo,
                                  ItemCode = grp.Key.ItemCode,
                                  SlNoQty = grp.Sum(r => r.Field<int>("SlQty"))
                              };


                DataTable dt = new DataTable();
                dt.Columns.Add("InspectionNo", typeof(string));
                dt.Columns.Add("ItemCode", typeof(string));
                dt.Columns.Add("Qty", typeof(double));

                foreach (var item in newSort)
                {
                    dt.Rows.Add(item.InspectionNo, item.ItemCode, item.SlNoQty);
                }

                if (DTMain.Rows[i]["ReceivedQty"].ToString()!= dt.Rows[0]["Qty"].ToString())
                {
                    
                    MessageBox.Show("Serial no mismatched in Row No : " + i + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                    return false;
                }

            }
            else
            {
                MessageBox.Show("SerialNo Details should not be empty for Row No : " + i + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
                return false;
            }

            return ChkQty;

        }


        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Stores Inward");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdStoreInward.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                   // FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    dtSl.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtDataTool.Rows.Clear();
                    Grdtool.Rows.Clear();
                   // GrdInnGRN.Rows.Clear();
                    GrdGrnSlMain.Rows.Clear();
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
            DS = BL.SelectStoreInward("",MdlAuto.StrAccYear,"","Fill");
         
            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                GrdOperation.Refresh();
            }

            //int row = DS.Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["StoreInwardNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DS.Rows[i]["InspectionNo"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Rows[i]["GrnNo"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = SW.SWGet_Name("partyName", "Tbl_VendorHd", "partyCode", DS.Rows[i]["VendorCode"].ToString());
            //        GrdOperation.Rows[i].Cells[4].Value = DS.Rows[i]["ItemCode"].ToString();
            //        GrdOperation.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
            //        GrdOperation.Rows[i].Cells[6].Value = DS.Rows[i]["AccpQty"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {
            
            DataTable DS = new DataTable();
            DS = BL.SelectStoreInward("", MdlAuto.StrAccYear, "", "ShowFill");

            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS;
                GrdOperation.Refresh();
            }

           
        }


        public void DisplayHeaderTable(String StoreInwNo)
        {
            GrdStoreInward.Rows.Clear();
            DataTable DS = new DataTable();
            DS = BL.SelectStoreInward(StoreInwNo,"","", "SelectHd");
            if (DS.Rows.Count > 0)
            {
                TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                //TxtGrnNo.Text = DS.Rows[0]["StoreInwardNo"].ToString();
                TxtStrInwDate.Text = Convert.ToDateTime(DS.Rows[0]["StoreInwardDate"]).ToString("dd/MM/yyyy");
            }
        }

        public void DisplayDtTable(String StoreInwNo)
        {
            try
            {
                GrdStoreInward.Rows.Clear();
                DataTable DS = new DataTable();
                DS = BL.SelectStoreInward(StoreInwNo,"","","SelectDt");
                int row = DS.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdStoreInward.Rows.Add();
                        GrdStoreInward.Rows[i].Cells[0].Value = DS.Rows[i]["InspectionNo"].ToString();
                        GrdStoreInward.Rows[i].Cells[1].Value = DS.Rows[i]["GrnNo"].ToString();
                        GrdStoreInward.Rows[i].Cells[2].Value = SW.SWGet_Name("partyName", "Tbl_VendorHd", "partyCode", DS.Rows[i]["VendorCode"].ToString());
                        GrdStoreInward.Rows[i].Cells[3].Value = DS.Rows[i]["ItemCode"].ToString();
                        GrdStoreInward.Rows[i].Cells[4].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdStoreInward.Rows[i].Cells[5].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdStoreInward.Rows[i].Cells[6].Value = DS.Rows[i]["InspQty"].ToString();
                        GrdStoreInward.Rows[i].Cells[8].Value = DS.Rows[i]["AccpQty"].ToString();
                        GrdStoreInward.Rows[i].Cells[7].Value = DS.Rows[i]["PndQty"].ToString();

                        GrdStoreInward.Rows[i].Cells[9].Value = DS.Rows[i]["InspWeight"].ToString();
                        GrdStoreInward.Rows[i].Cells[10].Value = DS.Rows[i]["PenWeight"].ToString();
                        GrdStoreInward.Rows[i].Cells[11].Value = DS.Rows[i]["RecWeight"].ToString();

                        GrdStoreInward.Rows[i].Cells[12].Value = DS.Rows[i]["Uom"].ToString();
                        GrdStoreInward.Rows[i].Cells[14].Value = DS.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayInnerSl(String Type, String InspNo)
        {
            try
            {
                if (BtnSubmit.Text == "&Update")
                {
                     dtSl.Rows.Clear();
                     dtSl= BL.SelectStoreInward("",Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value),"","SelectInnerSl");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayTool(String Type, string InspNo)
        {
            try
            {
                DtDataTool = BL.SelectStoreInward("", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "SelectTool");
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
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 7)
                    {
                        SW.SetFunctionalrights("Stores", "Stores Inward");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value);
                        string[] no = sp.Split('/');
                        TxtStkInwNo.Text = no[0].Substring(no[0].Length - 7, 7);
                        TxtAccYear.Text = no[1];
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value));
                        DisplayInnerSl("SelectInnerSl", Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value));
                        DisplayTool("SelectTool", Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value));
                        TbStrInwGrn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        //FillInnerGrid();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 8)
                    {

                        StrAction = "Delete";

                        SW.SetFunctionalrights("Stores", "Stores Inward");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }


                        string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_StoreInwardHd", "StoreInwardNo", Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value));
                          
                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();


                        DtInc = BL.SelectStoreInward(LocationCode, Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value), "", "IncNo");
                        DtMaxInc = BL.SelectStoreInward(LocationCode, Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value), "", "MaxIncNo");
                        if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        {
                            string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                            string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                            if (VarInc != VarIncMax)
                            {
                                MessageBox.Show("Allowed Only Last Entry", CompanyName);
                                return;

                            }
                        }
                        
                        
                        
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();

                            DeleteDtData = BL.SelectStoreInward(LocationCode, Convert.ToString(GrdOperation.CurrentRow.Cells["StoreInwardNo"].Value), "", "Delete");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSEntryNo.Clear();
                                FillGrid();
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

        private void TbStrInwGrn_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbStrInwGrn.SelectedTab.Text == "Edit")
                {
                    GrdStoreInward.Rows.Clear();
                    GrdGrnSlMain.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtStkInwNo.ReadOnly = true;
                    DtData1.Rows.Clear();
                    dtSl.Rows.Clear();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdStoreInward.Rows.Clear();
                        GrdGrnSlMain.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        DtData1.Rows.Clear();
                        dtSl.Rows.Clear();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                       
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            if (TxtSEntryNo.Text != "")
            {
                //GrdOperation.Rows.Clear();
                DataTable DS = new DataTable();
                DS = BL.SelectStoreInward(TxtSEntryNo.Text,"","", "TextChanged");
                GrdOperation.DataSource = DS;
                //int row = DS.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i < row; i++)
                //    {
                //        GrdOperation.Rows.Add();
                //        GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["StoreInwardNo"].ToString();
                //        GrdOperation.Rows[i].Cells[1].Value = DS.Rows[i]["InspectionNo"].ToString();
                //        GrdOperation.Rows[i].Cells[2].Value = DS.Rows[i]["GrnNo"].ToString();
                //        GrdOperation.Rows[i].Cells[3].Value = SW.SWGet_Name("partyName", "Tbl_VendorHd", "partyCode", DS.Rows[i]["VendorCode"].ToString());
                //        GrdOperation.Rows[i].Cells[4].Value = DS.Rows[i]["ItemCode"].ToString();
                //        GrdOperation.Rows[i].Cells[5].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString());
                //        GrdOperation.Rows[i].Cells[6].Value = DS.Rows[i]["RecdQty"].ToString();
                //    }
                //}
            }
        }

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("StrInw");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
            FrmV.ShowDialog(this);
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("StrInw");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                        FrmV.ShowDialog(this);
                        //CodeGen();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("StrInw");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            LblHelp2.Visible = true;
        }

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
        {
            LblHelp2.Visible = false;
        }

        private void FrmStoreInward_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "StoreInward", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "StoreInward", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }
        }

        private void GrdStoreInward_KeyDown(object sender, KeyEventArgs e)
        {

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    if (GrdStoreInward.CurrentCell.ColumnIndex == 6 || GrdStoreInward.CurrentCell.ColumnIndex == 7)
            //    {
            //        GrdStoreInward.CurrentCell = GrdStoreInward[6, GrdStoreInward.CurrentRow.Index + 1];
            //    }
            //    else
            //    {
            //        SW.SWGridLastColRowGen(GrdStoreInward, 0, 13);
            //    }
            //}
            //}

            // shar              //

            //if ((GrdStoreInward.CurrentCell.ColumnIndex == 7 && e.KeyCode == Keys.Enter))
            //{

            //    if (GrdStoreInward.CurrentRow.Cells[0].Value.ToString() != "" && GrdStoreInward.CurrentRow.Cells[0].Value != null)
            //    {
            //        string a = Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value);             
            //        string b = a.Substring(0,2);
            //        if (b == "TO")
            //        {


            //            if ((GrdStoreInward.CurrentCell.ColumnIndex == 7 && Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value) > 0))
            //            {
            //                Paneltool.Visible = true;
            //                Paneltool.BringToFront();

            //                TxtItem.Text = Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value);
            //                TxtItemName.Text = Convert.ToString(GrdStoreInward.CurrentRow.Cells[4].Value);
            //                Txtqty.Text = Convert.ToString(GrdStoreInward.CurrentRow.Cells[7].Value);
            //                // txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);

            //                if (StrAction == "Update" && DtDataTool.Rows.Count > 0)
            //                {

            //                    FillToolGrid(DtDataTool, "DtDataTool");
            //                }
            //                else
            //                {


            //                    int SINo1;
            //                    DataTable dt = new DataTable();
            //                    dt = BL.SelectStoreInward("",  TxtItem.Text,"", "MAXTOOL");
            //                    int row = dt.Rows.Count;
            //                    if (row > 0)
            //                    {
            //                        SINo1 = 1 + Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
            //                    }
            //                    else
            //                    {
            //                        SINo1 = 1;
            //                    }
            //                    //SINo1 = SW.SWGetMaxCode("Tbl_SupGrnTool", "SlNo", "", "", "", "");
            //                    Grdtool.Rows.Clear();
            //                    for (int i = 0; i <= Convert.ToDouble(Txtqty.Text) - 1; i++)
            //                    {
            //                        Grdtool.Rows.Add();

            //                        Grdtool.Rows[i].Cells[0].Value = Convert.ToString(TxtItem.Text) + "-" + string.Format("{0:D3}", i + SINo1);
            //                        Grdtool.Rows[i].Cells[1].Value = 1.0000;
            //                        Grdtool.Rows[i].Cells[2].Value = Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value);
            //                    }

            //                }
            //            }
            //        }
            //    }
            //}
  

            //SW.SWRowHeaderNo(GrdStoreInward);

        }

        private void FillToolGrid(DataTable DataTabTool, string st)
        {
            try
            {
                if (Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTabTool.ToString();
                    if (st == "DtDataTool")
                    {
                        Grdtool.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTabTool.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DataTabTool.Rows[inti]["StoreInwardNo"].ToString() == TxtLocationCode.Text + "" + TxtStkInwNo.Text + '/' + TxtAccYear.Text.Trim()))
                            {
                                Grdtool.Rows.Add();
                                Grdtool.Rows[intr].Cells[0].Value = DataTabTool.Rows[inti]["ItemCode"].ToString();
                                Grdtool.Rows[intr].Cells[1].Value = DataTabTool.Rows[inti]["Qty"].ToString();
                                Grdtool.Rows[intr].Cells[2].Value = DataTabTool.Rows[inti]["SampleItem"].ToString();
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

        private void GrdStoreInward_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWRowHeaderNo(GrdStoreInward);
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (GrdStoreInward.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                        string str = null;
                        str = DataTab.ToString();
                        if (st == "dtSl")
                        {
                            GrdGrnSlMain.Rows.Clear();
                            int inti = 0;
                            int intj = 0;
                            intj = DataTab.Rows.Count;
                            int intr = 0;
                            intr = 0;
                            for (inti = 0; inti <= intj - 1; inti++)
                            {

                                string GrnNo3 = SW.SWGet_Name("GrnNo", "TBL_SUPPINSPHD", "InspNo", Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value));
                                if ((dtSl.Rows[inti]["ItemCode"].ToString() == TxtSlItemCode.Text) && (dtSl.Rows[inti]["InspectionNo"].ToString()) == Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value) && (dtSl.Rows[inti]["GrnNo"].ToString())==GrnNo3) 
                                {
                                    GrdGrnSlMain.Rows.Add();
                                    GrdGrnSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                    GrdGrnSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();

                                    GrdGrnSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                                    GrdGrnSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["SerialNo"].ToString();
                                    GrdGrnSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["BSlNo"].ToString();

                                    if (Convert.ToInt32(DataTab.Rows[inti]["Accepted"]) == 1)
                                    {
                                        GrdGrnSlMain.Rows[intr].Cells[4].Value = true;
                                    }
                                    else
                                    {
                                        GrdGrnSlMain.Rows[intr].Cells[4].Value = false;

                                    }
                                    intr += 1;
                                }
                            }


                            if (String.IsNullOrEmpty(Convert.ToString(GrdGrnSlMain.Rows[0].Cells[0].Value)))
                            {

                                 
                                DataTable dts = new DataTable();
                                dts = BL.SelectStoreInward(Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value), Convert.ToString(TxtLocationCode.Text + "" + TxtStkInwNo.Text + '/' + TxtAccYear.Text), Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value), "InnerGridSlNo");
                                GrdGrnSlMain.Rows.Clear();
                                if (dts.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dts.Rows.Count; i++)
                                    {
                                        GrdGrnSlMain.Rows.Add();
                                        GrdGrnSlMain.Rows[i].Cells[0].Value = dts.Rows[i]["MfgLocationCode"].ToString();
                                        GrdGrnSlMain.Rows[i].Cells[1].Value = dts.Rows[i]["BatchNo"].ToString();
                                        GrdGrnSlMain.Rows[i].Cells[2].Value = dts.Rows[i]["SerialNo"].ToString();
                                        GrdGrnSlMain.Rows[i].Cells[3].Value = dts.Rows[i]["BSlNo"].ToString();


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

        private void FillInnerRecQty(DataTable DataTab, string st)
        {
            try
            {
                if (GrdStoreInward.CurrentRow.Cells[0].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "dtSl")
                    {
                        GrdGrnSlMain.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((dtSl.Rows[inti]["InspNo"].ToString() == Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value)) & (dtSl.Rows[inti]["GrnNo"].ToString() == Convert.ToString(GrdStoreInward.CurrentRow.Cells[1].Value)) & (dtSl.Rows[inti]["ItemCode"].ToString() == TxtSlItemCode.Text))// & (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdMatIssue.CurrentRow.Cells[3].Value)))
                            {
                                GrdGrnSlMain.Rows.Add();
                                if (Convert.ToInt32(DataTab.Rows[inti]["Accepted"]) == 1)
                                {
                                    GrdGrnSlMain.Rows[intr].Cells[4].Value = true;
                                }
                                else
                                {
                                    GrdGrnSlMain.Rows[intr].Cells[4].Value = false;

                                }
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

        private void GrdStoreInward_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void InnerDataDelSl(DataTable DT1)
        {
            try
            {
                String INSPNO = Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value);
                string Grnno1 = SW.SWGet_Name("GrnNo", "TBL_SUPPINSPHD", "InspNo", INSPNO);
                
                if (Grnno1 == "" || string.IsNullOrEmpty(Convert.ToString(Grnno1)))
                {
                    Grnno1 = SW.SWGet_Name("GrnNo", "SalesReturnInspHd", "InspNo", INSPNO);
                }
           
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    string Item = TxtSlItemCode.Text;
                    
                    while ((j > 0))
                    {
                        if ((dtSl.Rows[j - 1]["ItemCode"].ToString() == Item) && (dtSl.Rows[j - 1]["InspectionNo"].ToString() == Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value)) && (dtSl.Rows[j - 1]["GrnNo"].ToString() == Grnno1))
                        {
                            dtSl.Rows.Remove(dtSl.Rows[j - 1]);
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

        private void BtnInspOk_Click(object sender, EventArgs e)
        {
            string GrnNo = "";
            if (TxtSlGrnNo.Text == "")
            {
                return;
            }
            InnerDataDelSl(dtSl);
            if (TxtSlQty.Text != "" && TxtSlAccpQty.Text !="")
            {
                if (Convert.ToDouble(TxtSlQty.Text) == Convert.ToDouble(TxtSlAccpQty.Text))
                {

                }
                else
                {
                    MessageBox.Show("Total Accepted Quantity be equal to '" + TxtSlQty.Text + "'", SW.strCompanyName);
                    TxtSlAccpQty.Clear();
                    return;
                }
            }

            for (int i = 0; i < GrdGrnSlMain.RowCount - 1; i++)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true)
                {
                    String com = TxtLocationCode.Text + TxtStkInwNo.Text + "/" + TxtAccYear.Text;
                    DRowSl = dtSl.NewRow();
                    DRowSl["StoreInwardNo"] = Convert.ToString(com);
                    DRowSl["InspectionNo"] = Convert.ToString(GrdStoreInward.CurrentRow.Cells[0].Value);
                    DRowSl["GrnNo"] = Convert.ToString(GrdStoreInward.CurrentRow.Cells[1].Value);
                    DRowSl["MfgLocationCode"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[0].Value);
                    DRowSl["ItemCode"] = TxtSlItemCode.Text;
                    DRowSl["BatchNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                    DRowSl["SerialNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[2].Value);
                    DRowSl["BSlNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[3].Value);
                    if (Convert.ToBoolean(GrdGrnSlMain.Rows[i].Cells[4].Value) == true)
                    {
                        DRowSl["Accepted"] = "1";
                        DRowSl["SlQty"] = "1";
                    }
                    else
                    {
                        DRowSl["SlQty"] = "0";
                    }
                    DRowSl["TotalAcceptedQty"] = TxtSlAccpQty.Text;
                    DRowSl["SLNO"] = Convert.ToInt32(i + 1);

                    dtSl.Rows.Add(DRowSl);
                    DtAllocateSl = dtSl;
                }
            }
            panel1.Visible = false;
            GrpMain.Visible = true;
        }

        private void BtnInspCancl_Click(object sender, EventArgs e)
        {
            panel1.Visible = false;
            GrpMain.Visible = true;
            GrdGrnSlMain.Rows.Clear();
        }

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    GrdGrnSlMain.Rows[i].Cells[4].Value = true;
                   // GrdGrnSlMain.Rows[i].Cells[5].Value = false;
                }
                CellCalc();
            }
            else
            {
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    GrdGrnSlMain.Rows[i].Cells[4].Value = false;
                }
                CellCalc();
            }
        }
        private void CellCalc()
        {

            int count = 0;
            int count1 = 0;
            for (int k = 0; k < GrdGrnSlMain.Rows.Count - 1; k++)
            {
                if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[4].Value) == true)
                {
                    count++;
                }
                else if (Convert.ToBoolean(GrdGrnSlMain.Rows[k].Cells[5].Value) == true)
                {
                    count1++;
                }
                TxtSlAccpQty.Text = count.ToString();
                //TxtSlRejQty.Text = count1.ToString();
            }
        }

        private void GrdGrnSlMain_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            CellCalc();
     
        }

        private void GrdGrnSlMain_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            CellCalc();
        
        }

        private void GrdGrnSlMain_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                //if (GrdGrnSlMain.CurrentCell.ColumnIndex == 0)
                //{
                //    Callsearch("InnerPnd");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                //    FrmV.Show(this);
                //}
            }
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void GrdGrnSlMain_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void GrdGrnSlMain_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSlMain);
        }

        private void GrdStoreInward_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            for (int i = 0; i < GrdStoreInward.RowCount - 1; i++)
            {

                if (Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value) != "")
                {
                    //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value) > Convert.ToDouble(GrdStoreInward.Rows[i].Cells[6].Value))
                    //{
                    //    MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[6].Value) + "'", SW.strCompanyName);
                    //    GrdStoreInward.Rows[i].Cells[7].Value = "";
                    //}
                    //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value) > Convert.ToDouble(GrdStoreInward.Rows[i].Cells[9].Value))
                    //{
                    //    MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[9].Value) + "'", SW.strCompanyName);
                    //    GrdStoreInward.Rows[i].Cells[10].Value = "";
                    //}
                }

                String PurchaseUom = "", Uom = "";
                Uom = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));
                PurchaseUom = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));

                if (Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value) != "" && Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > 0.00)
                {
                    if (Uom != PurchaseUom)
                    {
                        if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) != Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value))
                        {
                            MessageBox.Show("Recevied Qty Should Equal To  Pending Qty  '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value) + "'", SW.strCompanyName);
                            GrdStoreInward.Rows[i].Cells[8].Value = "";
                        }
                        if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) > 0.00)
                        {
                            //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) != Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value))
                            //{
                            //    MessageBox.Show("Recevied Qty Should Equal To  Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value) + "'", SW.strCompanyName);
                            //    GrdStoreInward.Rows[i].Cells[11].Value = "";
                            //}
                        }
                    }
                }
                
            }
        }

        private void GrdStoreInward_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //if (Convert.ToString(GrdStoreInward.CurrentRow.Cells[1].Value) != "")
            //{
            //    if (Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value) > Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[6].Value))
            //    {
            //        MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[6].Value) + "'", SW.strCompanyName);
            //        GrdStoreInward.CurrentRow.Cells[7].Value = "";
            //    }
            //    if (Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[10].Value) > Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[9].Value))
            //    {
            //        MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[9].Value) + "'", SW.strCompanyName);
            //        GrdStoreInward.CurrentRow.Cells[10].Value = "";
            //    }
            //}
            for (int i = 0; i < GrdStoreInward.RowCount - 1; i++)
            {

                if (Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value) != "")
                {
                    if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value))
                    {
                        MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value) + "'", SW.strCompanyName);
                        GrdStoreInward.Rows[i].Cells[8].Value = "";
                    }
                    //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) > Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value))
                    //{
                    //    MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value) + "'", SW.strCompanyName);
                    //    GrdStoreInward.Rows[i].Cells[11].Value = "";
                    //}
                }
                String PurchaseUom = "", Uom = "";
                Uom = SW.SWGet_Name("Uom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));
                PurchaseUom = SW.SWGet_Name("PurchaseUom", "ViwItemDetails", "ItemCode", Convert.ToString(GrdStoreInward.Rows[i].Cells[3].Value));

                if (Convert.ToString(GrdStoreInward.Rows[i].Cells[1].Value) != "" && Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value)>0.00)
                {
                    if (Uom != PurchaseUom)
                    {
                        if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) != Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value))
                        {
                            MessageBox.Show("Recevied Qty Should Equal To  Pending Qty  '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[7].Value) + "'", SW.strCompanyName);
                            GrdStoreInward.Rows[i].Cells[8].Value = "";
                        }
                        if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) > 0.00)
                        {
                            //if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[11].Value) != Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value))
                            //{
                            //    MessageBox.Show("Recevied Qty Should Equal To  Pending Qty '" + Convert.ToDouble(GrdStoreInward.Rows[i].Cells[10].Value) + "'", SW.strCompanyName);
                            //    GrdStoreInward.Rows[i].Cells[11].Value = "";
                            //}
                        }
                    }
                }
            }

            //if (Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value)>0)
            //{

            //    if (GrdStoreInward.CurrentRow.Cells[0].Value.ToString() != "" && GrdStoreInward.CurrentRow.Cells[0].Value != null)
            //    {
            //        string a = Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value);
            //        string b = a.Substring(0, 2);
            //        if (b == "TO")
            //        {


            //            //if ((GrdStoreInward.CurrentCell.ColumnIndex == 8 && Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value) > 0))
            //            //{
            //                Paneltool.Visible = true;
            //                Paneltool.BringToFront();

            //                TxtItem.Text = Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value);
            //                TxtItemName.Text = Convert.ToString(GrdStoreInward.CurrentRow.Cells[4].Value);
            //                Txtqty.Text = Convert.ToString(GrdStoreInward.CurrentRow.Cells[7].Value);
            //                // txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);

            //                if (StrAction == "Update" && DtDataTool.Rows.Count > 0)
            //                {

            //                    FillToolGrid(DtDataTool, "DtDataTool");
            //                }
            //                else
            //                {


            //                    int SINo1;
            //                    DataTable dt = new DataTable();
            //                    dt = BL.SelectStoreInward("", TxtItem.Text, "", "MAXTOOL");
            //                    int row = dt.Rows.Count;
            //                    if (row > 0)
            //                    {
            //                        SINo1 = 1 + Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
            //                    }
            //                    else
            //                    {
            //                        SINo1 = 1;
            //                    }
            //                    //SINo1 = SW.SWGetMaxCode("Tbl_SupGrnTool", "SlNo", "", "", "", "");
            //                    Grdtool.Rows.Clear();
            //                    for (int i = 0; i <= Convert.ToDouble(Txtqty.Text) - 1; i++)
            //                    {
            //                        Grdtool.Rows.Add();

            //                        Grdtool.Rows[i].Cells[0].Value = Convert.ToString(TxtItem.Text) + "-" + string.Format("{0:D3}", i + SINo1);
            //                        Grdtool.Rows[i].Cells[1].Value = 1.0000;
            //                        Grdtool.Rows[i].Cells[2].Value = Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value);
            //                    }

            //                }
            //            }
            //        }
            //    //}
            //}


            SW.SWRowHeaderNo(GrdStoreInward);

        }

        private void GrdStoreInward_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdStoreInward);
        }

        private void GrdStoreInward_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdStoreInward);
        }

        private void GrdGrnSlMain_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (GrdStoreInward.CurrentCell.ColumnIndex == 0)
                {
                    //Callsearch("InnerPnd");
                    //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                    //FrmV.ShowDialog(this);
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

        private void GrdGrnSlMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdGrnSlMain.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    //Callsearch("InnerPnd");
                    //SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "StoreInward");
                    //FrmV.ShowDialog(this);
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

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void FrmStoreInward_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
              
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Stores Inward");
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

        private void TxtStrInwDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdStoreInward_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdStoreInward.CurrentCell.ColumnIndex == 8)
                {
                    if (Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[8].Value) > Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value))
                    {
                        MessageBox.Show("Recevied Qty Should Not Be Greater Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value) + "'", SW.strCompanyName);
                        GrdStoreInward.CurrentRow.Cells[8].Value = GrdStoreInward.CurrentRow.Cells[7].Value;
                    }
                    if (Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[8].Value) < Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value))
                    {
                        MessageBox.Show("Recevied Qty Should Not Be less Than Pending Qty '" + Convert.ToDouble(GrdStoreInward.CurrentRow.Cells[7].Value) + "'", SW.strCompanyName);
                        GrdStoreInward.CurrentRow.Cells[8].Value = GrdStoreInward.CurrentRow.Cells[7].Value;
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

        private bool ChkInnerQtyLinqStock()
        {
            bool ChkQty = true;
            DataTable DBData = new DataTable();
            try
            {
                DBData = BL.SelectStoreInward(TxtLocationCode.Text, MdlAuto.StrAccYear, "", "FillStoreInward");
                if (DBData.Rows.Count > 0)
                {
                    for (int i = 0; i < GrdStoreInward.Rows.Count-1; i++)
                    {
                        var Results = from row in DBData.AsEnumerable()
                                      where ((row.Field<string>("InspNo") == GrdStoreInward.Rows[i].Cells[0].Value.ToString()) 
                                      && (row.Field<string>("ItemCode") == GrdStoreInward.Rows[i].Cells[3].Value.ToString())
                                       && (row.Field<string>("GrnNo") == GrdStoreInward.Rows[i].Cells[1].Value.ToString()))
                                          select row;
                            DataTable Found = new DataTable();
                            if (Results.Any())
                            {
                                Found = Results.CopyToDataTable();
                            }

                            if (Found.Rows.Count > 0)
                            {
                                if (Convert.ToDouble(GrdStoreInward.Rows[i].Cells[8].Value) > Convert.ToDouble(Found.Rows[0]["Qty"].ToString()))//Convert.ToDouble(Found.Rows[0]["Qty"].ToString()))
                                {
                                    MessageBox.Show("This Inspection No " + Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value) + " Pnd Qty " + Found.Rows[0]["Qty"].ToString() + " is Mismatched,Please Refresh The Process", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    ChkQty = false;
                                    return false;
                                }
                            }
                            else
                            {
                                MessageBox.Show("This Inspection No " + Convert.ToString(GrdStoreInward.Rows[i].Cells[0].Value) + " Pnd Qty is : 0.00 ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                ChkQty = false;
                                return false;
                            }

                        }
                }
                else
                {
                    DBData.Rows.Clear();
                    MessageBox.Show("This Inspection No's are already Inwarded", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
                DBData.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
                MessageBox.Show("Please Contact Your Administrator!!!");
                return false;
            }
            return ChkQty;
        }

        private void TxtStrInwDate_Validated(object sender, EventArgs e)
        {
            if (SW.SWValidateDate(Convert.ToDateTime(TxtStrInwDate.Text).ToString("MM/dd/yyyy")) == false)
            {
                MessageBox.Show("Inward Date Should be Within the Accounting Year");
                TxtStrInwDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
           
        }

        private void BtnShowAll_Click_1(object sender, EventArgs e)
        {
            try
            {
                TxtSEntryNo.Clear();
                FillGrid1();
                TxtSEntryNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }   
        }

        private void GrdOperation_RowsAdded_1(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdOperation_RowsRemoved_1(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void button2_Click(object sender, EventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {

        }
        private void InnerDataDelPacking(DataTable DT1)
        {
            try
            {
                
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtStkInwNo.Text + '/' + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtDataTool.Rows[j - 1]["StoreInwardNo"].ToString() == InvNo && DtDataTool.Rows[j - 1]["SampleItem"].ToString() == Convert.ToString(GrdStoreInward.CurrentRow.Cells[3].Value)))
                        {
                            DtDataTool.Rows.Remove(DtDataTool.Rows[j - 1]);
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
      
        public void ReadTool()
        {
            InnerDataDelPacking(DtDataTool);
            for (int i = 0; i < Grdtool.RowCount - 1; i++)
            {
                DRowTool = DtDataTool.NewRow();
                DRowTool["StoreInwardNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtStkInwNo.Text + '/' + TxtAccYear.Text);
                DRowTool["ItemCode"] = Convert.ToString(Grdtool.Rows[i].Cells[0].Value);
                DRowTool["Qty"] = Convert.ToString(Grdtool.Rows[i].Cells[1].Value);
                DRowTool["SampleItem"] = Convert.ToString(Grdtool.Rows[i].Cells[2].Value);
                DRowTool["SlNo"] = Convert.ToInt32(i + 1);
                DRowTool["RowNo"] = Convert.ToInt32(Grdtool.CurrentRow.Index + 1);

                DtDataTool.Rows.Add(DRowTool);
                DtAllocateTool = DtDataTool;
            }
        }

        private void button3_Click_1(object sender, EventArgs e)
        {
            ReadTool();
            Paneltool.Visible = false;
            Grdtool.Rows.Clear();
        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            Grdtool.Rows.Clear();
            Paneltool.Visible = false;
            Paneltool.SendToBack();
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
        
