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
    public partial class FrmInwardNote : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult; 
        int IncNo;
        DataTable dt = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();

        DataTable DtData = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRow2 = null;
        DataTable DtData3 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataRow DRow3 = null;


        DataTable DtRange = new DataTable();
        

        public FrmInwardNote()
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

                    IncNo = SW.SWGetMaxCode("Tbl_StockInwardNoteHd", "IncNo", "LocationCode", "AccYear",TxtAccYear.Text, TxtLocationCode.Text);
                    TxtInwardNo.Text = "IN" + Convert.ToString(string.Format("{0:D4}", IncNo));
                    TxtInwardDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtInwardDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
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

                    IncNo = SW.SWGetMaxCode("Tbl_StockInwardNoteHd", "IncNo", "LocationCode", "AccYear", TxtAccYear.Text, TxtLocationCode.Text);
                    TxtInwardNo.Text = "IN" + Convert.ToString(string.Format("{0:D4}", IncNo));
                    
                }
            }
        }

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }

            DataTable DtInsert = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtLocationCode.Text + "" + TxtInwardNo.Text + '/' + TxtAccYear.Text;
            DataRow DRow = null;



            for (int i = 0; i < GrdSupGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["StockInwardNo"] = TxtLocationCode.Text + "" + TxtInwardNo.Text + '/' + TxtAccYear.Text;
                DRow["ItemCode"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);
                DRow["PndQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value);
                DRow["ReceivedQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                DRow["ShortageQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value);
                DRow["Uom"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[5].Value);
                DRow["PPC"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[6].Value);
                DRow["NOC"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[7].Value);
                DRow["Rate"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[8].Value);
                DRow["Amount"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[9].Value);
                DRow["Remarks"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[10].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate1 = DtData;
            }

            DtAllocate2 = DtData2;
            DtAllocate3 = DtData3;

            DtInsert = BL.InwardNote(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text, TxtInwardDate.Text, TxtInwardNo.Text.Substring(2, 4), TxtAccYear.Text,
            SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType,TxtLocationCode.Text, TxtLocationName.Text, TxtTransferNo.Text, TxtTransferDate.Text, TxtFrom.Text, TxtToCode.Text, DtAllocate1, DtAllocate2, DtAllocate3,txtTotalQty.Text,txtTotalAmount.Text
           );

            DataTable DeleteDtData = new DataTable();
            DeleteDtData = BL.SelectGACTransaction(com.ToString(), "STNINW", "Delete");

            string StateName1 = "";
            string StateName2 = "";
            StateName1 = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtFrom.Text);
            StateName2 = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtToCode.Text);
            string AccCode = "",EdAccCode="";
            string AccName = "",EdAccName="";
            if (StateName1.ToString() == StateName2.ToString())
            {
                AccCode = "A00406";
                AccName = "STOCK TRANSFER - INWARD (WITHIN STATE)";
            }
            else
            {
                AccCode = "A00405";
                AccName = "STOCK TRANSFER - INWARD (OTHER STATE)";
            }
            
            EdAccCode = "A00959";
            EdAccName = "EXCISE DUTY ON STN FROM FACTORY";


            Double DblTotal = 0,EdAmount = 0;
            string ItemCode = "" ;
            DataSet DsExcise = new DataSet();
            for (int i = 0; i < GrdSupGrn.Rows.Count - 1; i++)
            {
                DblTotal = DblTotal + Convert.ToDouble(GrdSupGrn.Rows[i].Cells[9].Value);

                    if (TxtFrom.Text == "FACT-C001")
                    {
                        DsExcise = BL.InvoiceDatas("ExciseValue", TxtLocationCode.Text, TxtTransferNo.Text, Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value), "", 0, 0, "", "", "");
                        int row = DsExcise.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            EdAmount = EdAmount + Convert.ToDouble(DsExcise.Tables[0].Rows[0]["EdAmount"]);
                        }
                    }
            }
          
           string Narration = "Stock Inward from " + TxtFromName.Text;
           DataTable dtTrans = new DataTable();


            if (TxtFrom.Text == "FACT-C001")
            {
                dtTrans = BL.GACTransaction(com.ToString(), TxtInwardDate.Text, AccCode, "", DblTotal.ToString(), TxtToName.Text, "", Narration, "STNINW", "BY", TxtAccYear.Text, "", TxtInwardDate.Text, "0", TxtToCode.Text, "", "", "Insert", "");
                dtTrans = BL.GACTransaction(com.ToString(), TxtInwardDate.Text, EdAccCode, "", EdAmount.ToString(),TxtToName.Text, "", Narration, "STNINW", "BY", TxtAccYear.Text, "", TxtInwardDate.Text, "0", TxtToCode.Text, "", "", "Insert", "");
                DblTotal = DblTotal + EdAmount;
                dtTrans = BL.GACTransaction(com.ToString(), TxtInwardDate.Text, "", TxtFrom.Text, DblTotal.ToString(), AccName, "", Narration, "STNINW", "TO", TxtAccYear.Text, "", TxtInwardDate.Text, "0", AccCode.ToString(), "", "", "Insert", "");
            }
            else
            {
                dtTrans = BL.GACTransaction(com.ToString(), TxtInwardDate.Text, AccCode, "", DblTotal.ToString(), TxtToName.Text, "", Narration, "STNINW", "BY", TxtAccYear.Text, "", TxtInwardDate.Text, "0", TxtToCode.Text, "", "", "Insert", "");
                dtTrans = BL.GACTransaction(com.ToString(), TxtInwardDate.Text, "", TxtFrom.Text, DblTotal.ToString(), AccName, "", Narration, "STNINW", "TO", TxtAccYear.Text, "", TxtInwardDate.Text, "0", AccCode.ToString(), "", "", "Insert", "");
            }


            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Inward No" + " " + Convert.ToString(TxtInwardNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            
                GrdSupGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData1.Clear();
                DtData2.Clear();
                DtData3.Clear();
                DtData.Clear();
                DtAllocate2.Rows.Clear();
                DtAllocate3.Rows.Clear();
                SW.SetFunctionalrights("Stores", "Stock Transfer In");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
               
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
               // FillGrid();
                TxtLocationCode.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "GoodsReceiptNote(Supplier)":
                        SW.SWComSearch("select distinct StockInwardNo,StockInwardDate,LocationCode from Tbl_StockInwardNoteHd where  Accyear='" + Convert.ToString(SWOT_MFG.MdlAuto.StrAccYear) + "' ", "GoodsReceiptNote(Supplier)", "StockInwardNo", "StockInwardDate", this, "where", "Inward No", "Inward Date", "Desc", "LocationCode", "Location Code", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

              
                    case "ToLocation":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "ToLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "selectDetails":
                       // SW.SWComSearch("select  a.InvoiceNo,a.InvoiceDate,a.LocationCode,a.LocationName, a.ToLocationCode,a.ToLocationName from   ViwStockInwardPnd a where  a.ToLocationCode='" + TxtLocationCode.Text + "' ", "selectDetails", "a.InvoiceNo", "a.InvoiceDate", this, "Where", "Invoice No", "Invoice Date", "Desc", "a.LocationCode", "From LocationCode", "a.LocationName", "From LocationName", "a.ToLocationCode", "To LocationCode", "a.ToLocationName", "To LocationName", "", "", "", 0, "");
                       // SW.SWComSearch("select  a.InvoiceNo,a.InvoiceDate,a.LocationCode, a.ToLocationCode,a.ProductCode,a.PndQty from   ViwStockInwardPnd a where  a.ToLocationCode='" + TxtLocationCode.Text + "' ", "selectDetails", "a.InvoiceNo", "a.InvoiceDate", this, "Where", "Invoice No", "Invoice Date", "Desc", "a.LocationCode", "From Location", "a.ToLocationCode", "To Location","a.ProductCode", "Item Code", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                        SW.SWComSearch("select  a.InvoiceNo,a.InvoiceDate,a.LocationCode, a.ToLocationCode,a.ProductCode,a.PndQty from   ViwStockInwardPnd a where  a.ToLocationCode='" + TxtLocationCode.Text + "'  and RIGHT(a.InvoiceNo,9)='" + MdlAuto.StrAccYear + "' ", "selectDetails", "a.InvoiceNo", "a.InvoiceDate", this, "Where", "Invoice No", "Invoice Date", "Desc", "a.LocationCode", "From Location", "a.ToLocationCode", "To Location", "a.ProductCode", "Item Code", "a.PndQty", "Pending Qty", "", "", "", 0, "");
                       break;


                    case "BatchLocation":
                        SW.SWComSearch("select distinct b.MfgPrefix,b.MfgCode,b.MfgName,a.BatchNo  from  Tbl_InvoiceSlMain a,Tbl_MFGLocation b where a.MfgLocationCode=b.MfgPrefix and a.InvoiceNo='"+ TxtTransferNo.Text +"' ", "BatchLocation", "b.MfgPreFix", "b.MfgCode", this, "where", "MFG Location", "Vendor Code", "ASC", "b.MfgName", "Vendor Name", "a.BatchNo", "Batch No", "", "", "", "", "", "", "", 0, "");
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
              //  int row = 0;
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "GoodsReceiptNote(Supplier)":
                        TxtSGrnNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocationCode.Text=FrmView.listvar;
                        TxtLocationName.Text=FrmView.ListSubVar;
                        GrdSupGrn.Rows.Clear();
                        break;
                   

                    case "BatchLocation":
                        int RowCount = GrdInwardSlMain.RowCount;
                        if ((GrdInwardSlMain.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdInwardSlMain.RowCount;
                            GrdInwardSlMain.Rows.Add();
                            GrdInwardSlMain.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdInwardSlMain.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar2;
                            GrdInwardSlMain.Rows[RowCount - 1].Cells[2].Selected = true;
                            GrdInwardSlMain.CurrentCell = GrdInwardSlMain.Rows[RowCount - 1].Cells[2];
                        }
                        else
                        {
                            GrdInwardSlMain.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdInwardSlMain.CurrentRow.Cells[1].Value = FrmView.ListSubVar2;
                            GrdInwardSlMain.CurrentRow.Cells[2].Selected = true;
                            GrdInwardSlMain.CurrentCell = GrdInwardSlMain.CurrentRow.Cells[2];
                        }
                        break;
                         

                   

                    case "selectDetails":

                        TxtTransferNo.Text = FrmView.listvar;
                        TxtTransferDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtFrom.Text = FrmView.ListSubVar1;
                        TxtFromName.Text = SW.SWGetTblFld("LocationName","Tbl_Location","LocationCode",FrmView.ListSubVar1,"","","","");
                        TxtToCode.Text = FrmView.ListSubVar2;
                        TxtToName.Text =  SW.SWGetTblFld("LocationName","Tbl_Location","LocationCode",FrmView.ListSubVar2,"","","","");
                        GrdSupGrn.Rows.Clear();
                        


                        DataTable Dt = new DataTable();
                        Dt = BL.InwardSelect1("SelectDetails",TxtTransferNo.Text,TxtFrom.Text,TxtLocationCode.Text);
                        if (Dt.Rows.Count > 0)
                        {
                           
                            for (int i = 0; i < Dt.Rows.Count; i++)
                            {
                                GrdSupGrn.Rows.Add();
                                GrdSupGrn.Rows[i].Cells[0].Value = Dt.Rows[i]["ProductCode"].ToString();
                                GrdSupGrn.Rows[i].Cells[1].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", Dt.Rows[i]["ProductCode"].ToString(), "", "", "", "");
                                GrdSupGrn.Rows[i].Cells[2].Value = Dt.Rows[i]["PndQty"].ToString();
                                GrdSupGrn.Rows[i].Cells[3].Value = Dt.Rows[i]["PndQty"].ToString();
                                GrdSupGrn.Rows[i].Cells[4].Value = 0.00;
                                GrdSupGrn.Rows[i].Cells[5].Value = Dt.Rows[i]["Uom"].ToString();
                                GrdSupGrn.Rows[i].Cells[6].Value = Dt.Rows[i]["PPC"].ToString();
                                GrdSupGrn.Rows[i].Cells[7].Value = Dt.Rows[i]["NOC"].ToString();
                                GrdSupGrn.Rows[i].Cells[8].Value = Dt.Rows[i]["Rate"].ToString();


                            }
                            TotalAmount();
                            ShortageQty();
                        }

                        GrdSupGrn.Focus();
                        break;

                  
                        

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String InwardNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.InwardSelect("SelectHd", InwardNo, "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    string[] no = InwardNo.Split('/');

                    TxtInwardNo.Text = no[0].Substring(no[0].Length - 6, 6);

                    if (Convert.ToString(DS.Tables[0].Rows[0]["StockInwardDate"]) == "")
                    {
                        TxtInwardDate.Text = "";
                    }
                    else
                    {
                        TxtInwardDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["StockInwardDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();

                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = DS.Tables[0].Rows[0]["LocationName"].ToString();
                    TxtFrom.Text = DS.Tables[0].Rows[0]["FrmLocationCode"].ToString();
                    TxtFromName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtFrom.Text, "", "", "", "");
                    TxtToCode.Text = DS.Tables[0].Rows[0]["ToLocationCode"].ToString();
                    TxtToName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtToCode.Text, "", "", "", "");
                    TxtTransferNo.Text = DS.Tables[0].Rows[0]["StockTransferNo"].ToString();
                    TxtAccY.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();

                    txtTotalQty.Text = DS.Tables[0].Rows[0]["TotalQty"].ToString();
                    txtTotalAmount.Text = DS.Tables[0].Rows[0]["TotalAmount"].ToString();
                    
                    
                    if (Convert.ToString(DS.Tables[0].Rows[0]["StockTransferDate"]) == "")
                    {
                        TxtTransferDate.Text = "";
                    }
                    else
                    {
                        TxtTransferDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["StockTransferDate"]).ToString("dd/MM/yyyy");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String InwardNo)
        {
            try
            {
                GrdSupGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.InwardSelect("SelectDt", InwardNo, "", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSupGrn.Rows.Add();
                        GrdSupGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdSupGrn.Rows[i].Cells[1].Value = SW.SWGetTblFld("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdSupGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PndQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ShortageQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GrdSupGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["PPC"].ToString();
                        GrdSupGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["NOC"].ToString();
                        GrdSupGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdSupGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GrdSupGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    }

                    TotalAmount();
                    ShortageQty();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPacking(String Type, string InwardNo)
        {
            try
            {
                DtData1 = BL.InwardSelect1("SelectInner", InwardNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void DisplaySerialNo(String Type, string InwardNo)
        {
            try
            {
                DtData2 = BL.InwardSelect1("SelectInner2", InwardNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySerialNoMain(String Type, string InwardNo)
        {
            try
            {
                DtData3 = BL.InwardSelect1("SerialNoMain", InwardNo, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        
               


        private void FrmSupGrn_Load(object sender, EventArgs e)
        {
            try
            {

                SW.SetFunctionalrights("Stores", "Stock Transfer In");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");

                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);

                SW.SWGridColor(GrdSupGrn);
                SW.SWRowHeaderNo(GrdSupGrn);

              

                SW.SWGridColor(GrdInwardSlMain);
                SW.SWRowHeaderNo(GrdInwardSlMain);

                GrdSupGrn.Enabled = true;
                DTP1.Value = DateTime.Now;
                SW.SWFormButtonStatus(this, "");

                TxtInwardNo.ReadOnly = true;

           //     FillGrid();
                TxtLocationCode.Focus();
                DTP1.MaxDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(5, 4)), 03, 31);
                DTP1.MinDate = new DateTime(Convert.ToInt32(SW.AccountYear().ToString().Substring(0, 4)), 04, 01);
                DtData.Columns.Add(new DataColumn("StockInwardNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("PndQty", typeof(double)));
                DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
                DtData.Columns.Add(new DataColumn("ShortageQty", typeof(double)));
                DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData.Columns.Add(new DataColumn("Rate", typeof(string)));
                DtData.Columns.Add(new DataColumn("PPC", typeof(string)));
                DtData.Columns.Add(new DataColumn("NOC", typeof(string)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(string)));
            
                DtData3.Columns.Add(new DataColumn("StockInwardNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BatchPreFix", typeof(string)));
                DtData3.Columns.Add(new DataColumn("StartingNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("EndingNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData3.Columns.Add(new DataColumn("RowNo", typeof(int)));
               
                DtData2.Columns.Add(new DataColumn("StockInwardNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MfgLocation", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BatchNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BatchQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SerialNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("BSlNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));



                DtData1.Clear();
                DtData2.Clear();
                DtData3.Clear();
                DtData.Clear();
                CodeGen();

                

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TotalSerialNo()
        {
            try
            {


                double RangeCount = 0;
                double StartNo = 0, EndNo = 0, TotalCount = 0;
                string PreFix = "";
                for (int i = 0; i < GrdInwardSlMain.Rows.Count - 1; i++)
                {


                    PreFix = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                    if (Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value) != "")
                    {
                        if (Convert.ToInt16(PreFix.Length) != 6)
                        {
                            MessageBox.Show("Batch Prefix Should Be Must 6 Digit", SW.strCompanyName);
                            GrdInwardSlMain.Rows[i].Cells[1].Value = "";
                            return;
                        }
                    }
                    StartNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[2].Value);
                    EndNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[3].Value);
                    RangeCount = (Convert.ToDouble(EndNo) - Convert.ToDouble(StartNo)) + 1;
                    TotalCount = TotalCount + RangeCount;
                }

                TxtTotal.Text = TotalCount.ToString();


                if (TxtTotal.Text == "")
                {
                    TxtTotal.Text = "0.0";

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            DS = BL.InwardSelect1("Fill", SWOT_MFG.MdlAuto.StrAccYear, "", "");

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
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["StockInwardNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["StockInwardDate"]).ToString("dd/MM/yyyy");
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Rows[i]["LocationCode"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(GrdOperation.Rows[i].Cells[2].Value));
            //    }
            //}
        }
        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            DS = BL.InwardSelect1("ShowFill", SWOT_MFG.MdlAuto.StrAccYear, "", "");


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
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["StockInwardNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["StockInwardDate"]).ToString("dd/MM/yyyy");
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Rows[i]["LocationCode"].ToString();
            //        GrdOperation.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(GrdOperation.Rows[i].Cells[2].Value));
            //    }
            //}
        }



     
         

        private void FillSerialNoGridMain(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData3")
                    {
                        GrdInwardSlMain.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData3.Rows[inti]["StockInwardNo"].ToString() == Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text.Trim())) && (DtData3.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            {
                                GrdInwardSlMain.Rows.Add();
                                GrdInwardSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchPreFix"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["StartingNo"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["EndingNo"].ToString();

                                intr += 1;
                            }



                        }


                        TotalSerialNo();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void FillInvoiceRange(DataTable DataTab, string st)
        {

            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtRange")
                    {
                        GrdInwardSlMain.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                                GrdInwardSlMain.Rows.Add();
                                GrdInwardSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["StartingNo"].ToString();
                                GrdInwardSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["EndingNo"].ToString();

                                intr += 1;

                        }


                        TotalSerialNo();
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }


        private void FrmSupGrn_KeyPress(object sender, KeyPressEventArgs e)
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtInwardDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                try
                {
                    TxtInwardDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtInwardDate.Text = "";
                        MessageBox.Show("Inward Date Should be Within the Accounting Year");
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }





        private void TxtSupCode_Leave(object sender, EventArgs e)
        {
            try
            {
                // LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtScheNo_Leave(object sender, EventArgs e)
        {
            try
            {
                //  LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPurOrdNo_Leave(object sender, EventArgs e)
        {
            try
            {
                // LblHelp.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtScheNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Schedule");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void TxtScheNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Schedule");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                        FrmV.Show(this);
                        e.Handled = true;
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

        private void TxtScheNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Schedule");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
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

        private void TxtGrnDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
              //  e.Handled = true;

                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtInwardDate);
                    }
                    else
                    {
                        e.Handled = false;
                    }



                }
                else
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if ((TxtInwardNo.Text != "") && (BtnSubmit.Text == "&Submit"))
                {
                    //if (SW.ChkRepeatData("Tbl_SupGrnHd", "GoodsReceiptNo", TxtGrnNo.Text + "/" + TxtAccYear.Text) == false)
                    //{
                    //    TxtGrnNo.Text = "";
                    //    TxtGrnNo.Focus();
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        //private void Tmpvar()
        //{
        //    String Tmpvar = "";
        //    Tmpvar = SW.SWGetTblFldExa("DcNo", "Tbl_SupGrnHd", "AccYear", TxtAccYear.Text, "DCNo", TxtDcNo.Text);
        //    if (Tmpvar != "")
        //    {
        //        if (MessageBox.Show("This DC No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
        //        {
        //            TxtDcNo.Clear();
        //            TxtDcNo.Focus();
        //        }
        //    }
        //}

        //private void Tmpvar1()
        //{
        //    String Tmpvar1 = "";
        //    Tmpvar1 = SW.SWGetTblFld("BillNo", "Tbl_SupGrnHd", "SupplierCode", TxtSupCode.Text, "AccYear", TxtAccYear.Text, "BillNo", TxtBillNo.Text);
        //    if (Tmpvar1 != "")
        //    {
        //        if (MessageBox.Show("This Bill No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
        //        {

        //        }
        //    }
        //}

        private void TxtGrnDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS5, lbldate1, 0);
                lbldate1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate1.Visible = false;
                if (TxtInwardDate.Text.Length < 10)
                {
                    SW.IsDate(TxtInwardDate.Text);
                    TxtInwardDate.Clear();
                    TxtInwardDate.Focus();
                }
                if (SW.SWValidateDate(Convert.ToDateTime(TxtInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtInwardDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    MessageBox.Show("Inward Date Should be Within the Accounting Year");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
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

        private void GrdSupGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSupGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSupGrn_FormClosing(object sender, FormClosingEventArgs e)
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
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Stock Transfer In");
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


        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_StockInwardNoteHd", "StockInwardNo", TxtLocationCode.Text+""+TxtInwardNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        DataSet DS = BL.InwardStockChecking("ChkTrans", TxtLocationCode.Text,Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text) , "", "", 0, 0);
                        int row = DS.Tables[0].Rows.Count;
                        if (Convert.ToInt16(DS.Tables[0].Rows[0][0]) > 0)
                        {
                            MessageBox.Show("This Inward Moved To Another Transaction", SW.strCompanyName);
                            return;
                        }

                    }
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSupGrn))
                    {

                        if (ChkInnerQty() == false)
                        {
                            return;
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            SW.SWFormButtonStatus(this, StrAction);
                            StrAction = "Save";
                            BtnSubmit.Text = "&Submit";
                            GrdSupGrn.Rows.Clear();
                            SW.SWCntrlsClear(this);
                            FillGrid();
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            CodeGen();
                            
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


 
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Stock Transfer In");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSupGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);

                    DtData1.Clear();
                    DtData2.Clear();
                    DtData3.Clear();
                    DtData.Clear();

                    
                    DtAllocate2.Rows.Clear();
                    DtAllocate3.Rows.Clear();

                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                  //  FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                   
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
                TxtSGrnNo.Clear();
                FillGrid1();
                TxtSGrnNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GoodsReceiptNote(Supplier)");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GoodsReceiptNote(Supplier)");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GoodsReceiptNote(Supplier)");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp2.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGrnNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdOperation.Rows.Clear();
                if (TxtSGrnNo.Text != "")
                {
                    DataTable DS = new DataTable();
                    DS = BL.InwardSelect1("TextChanged", TxtSGrnNo.Text, "", "");
                    GrdOperation.DataSource = DS;
                    //int row = DS.Rows.Count;
                    //if (row > 0)
                    //{
                    //    for (int i = 0; i < row; i++)
                    //    {
                    //        GrdOperation.Rows.Add();
                    //        GrdOperation.Rows[i].Cells[0].Value = DS.Rows[i]["StockInwardNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["StockInwardDate"]).ToString("dd/MM/yyyy");
                    //        GrdOperation.Rows[i].Cells[2].Value = DS.Rows[i]["LocationCode"].ToString();
                    //        GrdOperation.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(GrdOperation.Rows[i].Cells[2].Value));
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["LocationCode"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 0)
                    {
                        SW.SetFunctionalrights("Stores", "Stock Transfer In");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["StockInwardNo"].Value);
                        string[] no = sp.Split('/');
                        TxtInwardNo.Text = no[0].Substring(no[0].Length - 6, 6);

                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["StockInwardNo"].Value));

                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["StockInwardNo"].Value));
                        DisplaySerialNo("SelectInner2", sp.ToString());
                        DisplaySerialNoMain("SerialNoMain", sp.ToString());

                        TbSupGrn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        //FillInnerGrid();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 1)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Stock Transfer In");
                        // Temp 
                        //if (MdlAuto.StrDelete == "0" || MdlAuto.StrDelete == "1")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        DataSet DS = BL.InwardStockChecking("ChkTrans", TxtLocationCode.Text, Convert.ToString(GrdOperation.CurrentRow.Cells["StockInwardNo"].Value), "", "", 0, 0);
                        int row = DS.Tables[0].Rows.Count;
                        if (Convert.ToInt16(DS.Tables[0].Rows[0][0])>0)
                        {
                            MessageBox.Show("This Stock Inward Moved To Invoice", SW.strCompanyName);
                            return;
                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();

                                DeleteDtData = BL.SelectGACTransaction(Convert.ToString(GrdOperation.CurrentRow.Cells["StockInwardNo"].Value), "STNINW", "Delete");

                                DeleteDtData = BL.InwardDelete("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells["StockInwardNo"].Value), "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSGrnNo.Clear();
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbSupGrn_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSupGrn.SelectedTab.Text == "Edit")
                {
                    GrdSupGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtInwardNo.ReadOnly = true;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdSupGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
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

        private void FrmSupGrn_Activated(object sender, EventArgs e)
        {
            try
            {
                //String Temp = "";

                MdlAuto.StrUpate = "1";

                MdlAuto.StrDelete = "1";




            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupGrn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSupGrn);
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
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
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                        FrmV.ShowDialog(this);
                        CodeGen();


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

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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





      


     

        private void InnerDataDelSerialNo(DataTable DT1, string ItemCode)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData2.Rows[j - 1]["StockInwardNo"].ToString() == InvNo && DtData2.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(ItemCode)))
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

        private void InnerDataDelMainSl(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData3.Rows[j - 1]["StockInwardNo"].ToString() == InvNo && DtData3.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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
            InnerDataDelMainSl(DtData3);
            for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + '/' + TxtAccYear.Text);
                DRow3["ItemCode"] = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                DRow3["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                DRow3["MfgLocationCode"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                DRow3["BatchPreFix"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                DRow3["StartingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[2].Value);
                DRow3["EndingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[3].Value);
                DRow3["SlNO"] = Convert.ToInt32(i + 1);
                DRow3["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
        }


         

       

        
        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            try
            {
                PnlSlNo.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        

       

       
       
        

        private void PnlGrnserial_Paint(object sender, PaintEventArgs e)
        {

        }


        private void calculate()
        {

            Double _ReceivedQty,  _PndQty;
            for (int i = 0; i < GrdSupGrn.RowCount - 1; i++)
            {
                _PndQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value);
                _ReceivedQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
         
                if (_ReceivedQty > _PndQty)
                {
                    MessageBox.Show("Received Quantity should not be greater than Pending Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    GrdSupGrn.Rows[i].Cells[3].Value = "0";
                    return;
                }
                TotalAmount();
                ShortageQty();
            }


        }

         

        

        

       

       

        private void TxtFrom_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransferNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("selectDetails");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransferNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("selectDetails");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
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

        private void TxtTransferNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("selectDetails");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    // CodeGen();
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

        private void TxtFrom_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("FromLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
            FrmV.ShowDialog(this);
        }

        private void TxtToCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    // CodeGen();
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

        private void TxtToCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ToLocation");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
            FrmV.ShowDialog(this);
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTransferDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            //DataTable Dt = new DataTable();
            //Dt = BL.InwardSelect1("SelectDetails1", "", "", TxtLocationCode.Text);
            //if (Dt.Rows.Count > 0)
            //{
            //    String ToLoc = Dt.Rows[0]["ToLocationCode"].ToString();
            //    if (TxtLocationCode.Text == ToLoc)
            //    {
            //        TxtTransferNo.Focus();
            //    }

            //}
        }

        private void TxtLocationName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtLocationName_Validated(object sender, EventArgs e)
        {
            //DataTable Dt = new DataTable();
            //Dt = BL.InwardSelect1("SelectDetails1", "", "", TxtToCode.Text);
            //if (Dt.Rows.Count > 0)
            //{
            //    String ToLoc = Dt.Rows[0]["ToLocationCode"].ToString();
            //    if (TxtLocationCode.Text == ToLoc)
            //    {
            //        TxtTransferNo.Focus();
            //    }
            //    else
            //    {

            //    }
            //}
        }

        private void GrdSupGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSupGrn.CurrentCell.ColumnIndex == 2 || GrdSupGrn.CurrentCell.ColumnIndex == 3 || GrdSupGrn.CurrentCell.ColumnIndex == 5)
                {
                    calculate();
                }
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != "")
                {
                    ShortageQty();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSupGrn.CurrentCell.ColumnIndex == 2 || GrdSupGrn.CurrentCell.ColumnIndex == 3 || GrdSupGrn.CurrentCell.ColumnIndex == 5)
                {
                    calculate();
                }
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != "")
                {
                    ShortageQty();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupGrn_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWGridLastColRowGen(GrdSupGrn, 9, 13);
            }

            string SlType = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
            if (SlType == "Yes")
            {
                if ((GrdSupGrn.CurrentCell.ColumnIndex == 5 && e.KeyCode == Keys.Enter))
                {

                    PnlSlNo.Visible = true;
                    PnlSlNo.BringToFront();
                    GrdInwardSlMain.ClearSelection();
                    TxtSlItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                    TxtSlItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[1].Value);
                    TxtSlQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[3].Value);


                   
                    DtRange.Clear();
                    // DtRange = BL.InwardSelect1("SelectInvoiceRange", TxtTransferNo.Text, TxtSlItemCode.Text, "");
                    DtRange = BL.InwardSerialNo(TxtFrom.Text, TxtSlItemCode.Text, TxtTransferNo.Text);
                    if (DtRange.Rows.Count > 0)
                    {

                        FillInvoiceRange(DtRange, "DtRange");
                    }


                    if (DtRange.Rows.Count > 0)
                    {
                        FillInvoiceRange(DtRange, "DtRange");
                    }

                    //if (DtData3.Rows.Count > 0)
                    //{
                    //    FillSerialNoGridMain(DtData3, "DtData3");
                    //}
                }
            }



        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {

            if (TxtSlItemCode.Text != "")
            {
                string Location = "", Batch = "";
                double StartNo = 0.0, EndNo = 0.0;

                if (Math.Round(Convert.ToDouble(TxtSlQty.Text), 0)-Math.Round(Convert.ToDouble(TxtTotal.Text), 0)==0)
                {
                    GrdInwardSerial.Rows.Clear();
                    for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
                    {
                        Location = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                        Batch = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                        StartNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[2].Value);
                        EndNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[3].Value);
                        GenerateSerialNo(Location, Batch, StartNo, EndNo);

                    }


                    if (ChkInnerStockQty() == false)
                    {
                        return;
                    }

                    ReadMainSerialNo(TxtSlItemCode.Text);
                    ReadSerialNo(TxtSlItemCode.Text);
                    PnlSlNo.Visible = false;


                    foreach (DataGridViewRow dgvrow in GrdSupGrn.Rows)
                    {
                        GrdSupGrn.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
                    }
                }

                else
                {
                    MessageBox.Show("Total Qty Not Greaterthen ReceivedQty", SW.strCompanyName);
                    return;
                }
            }





        }



        private bool ChkInnerStockQty()
        {

            bool ChkQty = true;
            String PartNo, BatchNo, MfgLocation;
            Double IssQty, StkQty, OldQty, StartNo = 0, EndingNo = 0;
            StkQty = 0;
            IssQty = 0; OldQty = 0;
            for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
            {

                DataSet DS = new DataSet();
                IssQty = 1;

                PartNo = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                MfgLocation = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                BatchNo = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                StartNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[2].Value);
                EndingNo = Convert.ToDouble(GrdInwardSlMain.Rows[i].Cells[3].Value);

                int row = 0;

                if (StrAction == "Update")
                {
                    DS = BL.InwardStockChecking("ChkTransOld", TxtLocationCode.Text, TxtLocationCode.Text + "" + TxtInwardNo.Text + "/" + TxtAccYear.Text, PartNo, BatchNo, StartNo, EndingNo);
                    OldQty = 0;
                    row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (DS.Tables[0].Rows[0]["OldQty"] != DBNull.Value)
                        {
                            OldQty = Convert.ToDouble(DS.Tables[0].Rows[0]["OldQty"]);
                        }
                    }
                }


                DS = BL.InwardStockChecking("ChkStockRange", TxtLocationCode.Text, MfgLocation, PartNo, BatchNo, StartNo, EndingNo);
                StkQty = 0;
                row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (DS.Tables[0].Rows[0]["StkQty"] != DBNull.Value)
                    {
                        if ((Convert.ToDouble(DS.Tables[0].Rows[0]["StkQty"]) - OldQty) != 0)
                        {
                            MessageBox.Show("Already Stock Available  in Row No " + Convert.ToInt16(i + 1) + " is ::" + StkQty, SW.strCompanyName);
                            GrdInwardSlMain.Focus();
                            ChkQty = false;
                            return ChkQty;
                        }
                    }
                }


                IssQty = (EndingNo - StartNo) + 1;
                DS = BL.InwardStockChecking("ChkRange", TxtLocationCode.Text, TxtTransferNo.Text, PartNo, BatchNo, StartNo, EndingNo);

                row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (DS.Tables[0].Rows[0]["StkQty"] != DBNull.Value)
                    {
                        StkQty = Convert.ToDouble(DS.Tables[0].Rows[0]["StkQty"]);
                    }
                }





                if (IssQty > StkQty + OldQty)
                {
                    MessageBox.Show("Available Stock Quantity in Row No " + i + " is ::" + StkQty, SW.strCompanyName);
                    GrdInwardSlMain.Rows[i].Cells[2].Value = "";
                    ChkQty = false;
                    return ChkQty;
                }


            }

            return ChkQty;
        }





        private bool ChkInnerQty()
        {

              bool ChkQty = true;

              DataTable DTMain = new DataTable();
              DataRow DRow1;

              DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
              DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
             

              for (int i = 0; i < GrdSupGrn.RowCount - 1; i++)
              {
                  DRow1 = DTMain.NewRow();
                  DRow1["ItemCode"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);
                  DRow1["ReceivedQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                  DTMain.Rows.Add(DRow1);
              }

            
              DataSet DS = new DataSet();
              DS = BL.CheckInwardInnerQty("", DTMain, DtData2, DtAllocate3, "InnerChk");
               
              int row = DS.Tables[0].Rows.Count;
              if (row > 0)
              {
                  if(Convert.ToString(DS.Tables[0].Rows[0]["Result"])=="OK")
                  {
                      ChkQty=true;
                  }
                  else
                  {
                      MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                      ChkQty=false;
                  }
              }
              DTMain.Rows.Clear();  
              return ChkQty;
        }



        private void GenerateSerialNo(String Location, String BatchNo, double StartingNo, double EndingNo)
        {
            try
            {

                double RangeCount = 0;
                int RowCount = 0;
                RangeCount = (Convert.ToDouble(EndingNo) - Convert.ToDouble(StartingNo)) + 1;
                RowCount = GrdInwardSerial.RowCount;

                if (RowCount == 0)
                {
                    GrdInwardSerial.Rows.Clear();
                }
                int i = 0;
                if (RangeCount > 0)
                {
                    while (i < RangeCount)
                    {
                        RowCount = GrdInwardSerial.RowCount;
                        GrdInwardSerial.Rows.Add();
                        GrdInwardSerial.Rows[RowCount - 1].Cells[0].Value = Convert.ToString(Location);
                        GrdInwardSerial.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(BatchNo);
                        GrdInwardSerial.Rows[RowCount - 1].Cells[2].Value = "1";
                        GrdInwardSerial.Rows[RowCount - 1].Cells[3].Value = Convert.ToString(Location) + "-" + BatchNo + "-" + (Convert.ToDouble(StartingNo) + Convert.ToDouble(i));
                        GrdInwardSerial.Rows[RowCount - 1].Cells[4].Value = (Convert.ToDouble(StartingNo) + Convert.ToInt16(i));
                        RowCount++;
                        i++;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ReadSerialNo(string ItemCode)
        {
            InnerDataDelSerialNo(DtData2, ItemCode);
            for (int i = 0; i < GrdInwardSerial.RowCount; i++)
            {
                DRow2 = DtData2.NewRow();
                DRow2["StockInwardNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + '/' + TxtAccYear.Text);
                DRow2["ItemCode"] = Convert.ToString(ItemCode);

                DRow2["MfgLocation"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[0].Value);
                DRow2["BatchNo"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[1].Value);
                DRow2["BatchQty"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[2].Value);
                DRow2["SerialNo"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[3].Value);
                DRow2["BSlNo"] = Convert.ToString(GrdInwardSerial.Rows[i].Cells[4].Value);
                DRow2["SlNO"] = Convert.ToInt32(i + 1);
                DRow2["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);
                DtData2.Rows.Add(DRow2);
                DtAllocate2 = DtData2;
            }
        }

        public void ReadMainSerialNo(string ItemCode)
        {
            InnerDataDelMainSl(DtData3);
            for (int i = 0; i < GrdInwardSlMain.RowCount - 1; i++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["StockInwardNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtInwardNo.Text + '/' + TxtAccYear.Text);
                DRow3["ItemCode"] = Convert.ToString(ItemCode);
                DRow3["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                DRow3["MfgLocationCode"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[0].Value);
                DRow3["BatchPreFix"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[1].Value);
                DRow3["StartingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[2].Value);
                DRow3["EndingNo"] = Convert.ToString(GrdInwardSlMain.Rows[i].Cells[3].Value);
                DRow3["SlNO"] = Convert.ToInt32(i + 1);
                DRow3["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
        }

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            try
            {
                PnlSlNo.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdInwardSlMain, 0, 13);
                }

                if (e.KeyCode == Keys.F1)
                {

                    if (GrdInwardSlMain.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BatchLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Inward");
                        FrmV.Show(this);
                    }

                }


                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }



                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdInwardSlMain);
                }
                ////}
                ////if (e.KeyCode == Keys.F3)
                ////{
                ////    DataGridViewRow DataGrid = new DataGridViewRow();
                ////    GrdInwardSlMain.Rows.Insert(GrdInwardSlMain.CurrentRow.Index, DataGrid);
                ////}

                SW.SWRowHeaderNo(GrdInwardSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (GrdInwardSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdInwardSlMain_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdInwardSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSupGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                string SlType = SW.SWGet_Name("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
                if (SlType == "Yes")
                {

                    calculate();

                    if (GrdSupGrn.CurrentRow.Cells[0].Value.ToString() != "" && GrdSupGrn.CurrentRow.Cells[0].Value != null)
                    {
                        if ((GrdSupGrn.CurrentCell.ColumnIndex == 3 && Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[3].Value) > 0))
                        {
                            PnlSlNo.Visible = true;
                            PnlSlNo.BringToFront();
                            GrdInwardSlMain.Rows.Clear();
                            GrdInwardSlMain.ClearSelection();
                            TxtSlItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                            TxtSlItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[1].Value);
                            TxtSlQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[3].Value);


                            DtRange.Clear();
                            // DtRange = BL.InwardSelect1("SelectInvoiceRange", TxtTransferNo.Text, TxtSlItemCode.Text, "");
                            DtRange = BL.InwardSerialNo(TxtFrom.Text,TxtSlItemCode.Text,TxtTransferNo.Text);
                            if (DtRange.Rows.Count > 0)
                            {

                                FillInvoiceRange(DtRange, "DtRange");
                            }


                            if (DtData3.Rows.Count > 0 && StrAction=="Update")
                            {
                                FillSerialNoGridMain(DtData3, "DtData3");
                            }
                        }
                    }
                }


            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
            
            }

        }


        private void TotalAmount()
        {

            try
            {

                double Qty = 0, Rate = 0, Amount = 0, TotalQty = 0; 

                for (int i = 0; i < GrdSupGrn.Rows.Count - 1; i++)
                {
                  
                    Qty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                   Rate = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[8].Value);
                    Amount = Amount + (Qty * Rate);
                    GrdSupGrn.Rows[i].Cells[9].Value = (Qty * Rate);
                    TotalQty = TotalQty + Qty;
                }

                txtTotalAmount.Text = Amount.ToString();
                txtTotalQty.Text = TotalQty.ToString();
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);
            
            }

        }

        private void ShortageQty()
        {
            try
            {
                double Qty = 0, AdvisedQty = 0, ShortageQty = 0;

                for (int i = 0; i < GrdSupGrn.Rows.Count - 1; i++)
                {
                    AdvisedQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value);
                    if (string.IsNullOrEmpty(Convert.ToString(GrdSupGrn.Rows[i].Cells[3].Value)))
                    {
                        GrdSupGrn.Rows[i].Cells[3].Value = 0.00;
                    }
                    Qty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                    ShortageQty = AdvisedQty - Qty;
                    GrdSupGrn.Rows[i].Cells[4].Value = ShortageQty;
                    
                }

             
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), SW.strCompanyName);

            }
        }

        private void TxtToCode_Leave(object sender, EventArgs e)
        {
            GrdSupGrn.Focus();
        }

        private void TxtTransferDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdSupGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void txtTotalQty_TextChanged(object sender, EventArgs e)
        {

        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }



    }
}

