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
    public partial class FrmCustGrn : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        DataTable DtData = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate7 = new DataTable();

        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtData7 = new DataTable();
        DataRow DRow7 = null;
        DataRow DRow = null;
        DataRow DRow6 = null;
       
        public FrmCustGrn()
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
       
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_CustGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtGRNNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtGRNDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGRNDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGRNDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    txtSecurityNo.Focus();
                }
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_CustGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtGRNNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGRNDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGRNDate.Text = "";
                        MessageBox.Show("Grn Date Should be Within the Accounting Year");
                    }
                    TxtCustCode.Focus();
                }
            }
        }

        private bool ChkInnerBinQtyLinq(DataTable DTMain2, int i, bool ChkQty)
        {
            var Results = from row in DtData7.AsEnumerable()
                          where ((row.Field<string>("GrnNo") == DTMain2.Rows[i]["GrnNo"].ToString()) && (row.Field<string>("ItemCode") == DTMain2.Rows[i]["ItemCode"].ToString()))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                var newSort = from row in DtData7.AsEnumerable()
                              where ((row.Field<string>("GrnNo") == DTMain2.Rows[i]["GrnNo"].ToString()) && (row.Field<string>("ItemCode") == DTMain2.Rows[i]["ItemCode"].ToString()))
                              group row by new { InspNo = row.Field<string>("GrnNo"), JobCardNo = row.Field<string>("ItemCode") } into grp
                              select new
                              {
                                  InspNo = grp.Key.InspNo,
                                  JobCardNo = grp.Key.JobCardNo,
                                  AccQty = grp.Sum(r => r.Field<double>("lOTQty")),

                              };


                DataTable dt = new DataTable();
                dt.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                dt.Columns.Add(new DataColumn("lOTQty", typeof(double)));


                foreach (var item in newSort)
                {
                    dt.Rows.Add(item.InspNo, item.JobCardNo, item.AccQty);
                }

                if (DTMain2.Rows[i]["ReceivedQty"].ToString() != dt.Rows[0]["lOTQty"].ToString())
                {
                    int k = i + 1;
                    MessageBox.Show("lOT Qty is Mismatched in Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                    return false;
                }

            }
            else
            {
                int k = i + 1;
                MessageBox.Show("lOT Qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                ChkQty = false;
                return false;
            }

            return ChkQty;

        }

        private bool ChkLotInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain2 = new DataTable();
            DataRow DRow2;

            try
            {

                DTMain2.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DTMain2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                // DTMain2.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DTMain2.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


                for (int i = 0; i < GrdCustGrn.Rows.Count - 1; i++)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdCustGrn.Rows[i].Cells[0].Value));
                    if (a == "Yes")
                    {

                        DRow2 = DTMain2.NewRow();
                        DRow2["GrnNo"] = TxtLocationCode.Text + TxtGRNNo.Text + "/" + TxtAccYear.Text;
                        DRow2["ItemCode"] = Convert.ToString(GrdCustGrn.Rows[i].Cells[0].Value);
                        DRow2["ReceivedQty"] = Convert.ToDouble(GrdCustGrn.Rows[i].Cells[4].Value);
                        DTMain2.Rows.Add(DRow2);

                    }
                }

                if (DTMain2.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain2.Rows.Count; i++)
                    {
                        if (DTMain2.Rows[i]["GrnNo"].ToString() != "" && DTMain2.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerBinQtyLinq(DTMain2, i, ChkQty) == false)
                            {
                                return false;
                            }

                        }
                        else if (DTMain2.Rows[i]["GrnNo"].ToString() == "" && DTMain2.Rows[i]["ItemCode"].ToString() != "")
                        {
                            if (ChkInnerBinQtyLinq(DTMain2, i, ChkQty) == false)
                            {
                                return false;
                            }
                        }
                    }
                }

                DTMain2.Rows.Clear();

            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return ChkQty;
        }

        private void InsertTable(string FlagType)
        {
            //byte[] imgbyte1 = null;
            if (StrAction == "Save")
            {
                CodeGenNew();
            }

          //  byte[] imgbyte1 = null;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;

            DtData.Columns.Add(new DataColumn("GrnNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("AdvisedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));          
            DtData.Columns.Add(new DataColumn("ShortageQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));

            for (int i = 0; i < GrdCustGrn.RowCount - 1; i++)
            {

                string Inc = "Swot";
                using
                     (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                {

                    var rslt = SW.GenerateBarCode(500, 200, Inc);
                    rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                    //imgbyte1 = ms.ToArray();
                }

                DRow = DtData.NewRow();
                DRow["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + '/' + TxtAccYear.Text);
                DRow["ItemCode"] = Convert.ToString(GrdCustGrn.Rows[i].Cells[0].Value);
                DRow["PartCode"] = Convert.ToString(GrdCustGrn.Rows[i].Cells[2].Value);
                DRow["AdvisedQty"] = Convert.ToDouble(GrdCustGrn.Rows[i].Cells[3].Value);
                DRow["ReceivedQty"] = Convert.ToDouble(GrdCustGrn.Rows[i].Cells[4].Value);
                DRow["ShortageQty"] = Convert.ToDouble(GrdCustGrn.Rows[i].Cells[5].Value);
                DRow["Uom"] = Convert.ToString(GrdCustGrn.Rows[i].Cells[6].Value);
                DRow["Remarks"] = Convert.ToString(GrdCustGrn.Rows[i].Cells[8].Value);
              //  DRow["Remarks"] = Convert.ToString(GrdCustGrn.Rows[i].Cells[7].Value);
                DRow["SlNo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtAllocate = DtData;
            DtAllocate7 = DtData7;

            DtInsert = BL.CustGrn(TxtLocationCode.Text, TxtLocationName.Text, Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + "/" + TxtAccYear.Text),
            TxtGRNDate.Text, TxtGRNNo.Text, TxtAccYear.Text, CmbGrnType.Text, txtSecurityNo.Text, txtSecurityDt.Text, TxtCustCode.Text, TxtCustName.Text, TxtCustDcNo.Text,
            TxtCustDcDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
            FlagType, DtAllocate, CmbMaterialType.Text, DtAllocate7);
          
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //GenerateBarCode();
                //string a = SW.SWGet_Name("BinNo", "Tbl_CustGrnBin", "GrnNo", Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + "/" + TxtAccYear.Text));
                //if (a != "")
                //{
                //    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //    {
                //        FrmRptView frmrep = new FrmRptView("Reports\\BarCodeCustGrn.rpt", ("({ViwBarCustGrnStock.GrnNo} = '") + Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + "/" + TxtAccYear.Text) + "')", "Bt", "", "", 0, "");
                //        frmrep.Show();
                //        frmrep.BringToFront();
                //    }
                //}
                DtData.Rows.Clear();
                DtData7.Rows.Clear();
                GrdCustGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Customer GRN");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");               
                FillGrid();
                CmbMaterialType.SelectedIndex = -1;
                CodeGen();
                GrdLot.Rows.Clear();
                PnlLot.Visible = false;
                PnlLot.SendToBack();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        //public void GenerateBarCode()
        //{
        //    DataTable dt = new DataTable();
        //    byte[] imgbyte = null;
        //    int Max = DtAllocate7.Rows.Count;
        //    if (Max > 0)
        //    {
        //        for (int i = 0; i < Max; i++)
        //        {
        //            using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        //            {

        //                string BRCode = DtAllocate7.Rows[i]["BarCode"].ToString();
        //                var rslt = SW.GenerateBarCode(500, 200, BRCode);
        //                rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
        //                imgbyte = ms.ToArray();
        //                dt = BL.CustGrn(TxtLocationCode.Text, TxtLocationName.Text, BRCode,
        //              TxtGRNDate.Text, TxtGRNNo.Text, TxtAccYear.Text, CmbGrnType.Text, txtSecurityNo.Text, txtSecurityDt.Text, TxtCustCode.Text, TxtCustName.Text, TxtCustDcNo.Text,
        //             TxtCustDcDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
        //             "InsertBRCode", DtAllocate, CmbMaterialType.Text, DtAllocate7, imgbyte);
        //            }
        //        }

        //    }
        //}

        //public void GenerateBarCode()
        //{
        //    DataTable dt = new DataTable();
        //    byte[] imgbyte = null;
        //    int Max = DtAllocate7.Rows.Count;
        //    // string com = TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text;
        //    if (Max > 0)
        //    {
        //        for (int i = 0; i < Max; i++)
        //        {
        //            using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        //            {

        //                string BRCode = DtAllocate7.Rows[i]["BarCode"].ToString();
        //                var rslt = SW.GenerateBarCode(500, 200, BRCode);
        //                rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
        //                imgbyte = ms.ToArray();

        //                dt = BL.CustGrn(TxtLocationCode.Text, TxtLocationName.Text, BRCode,
        //           TxtGRNDate.Text, TxtGRNNo.Text, TxtAccYear.Text, CmbGrnType.Text, txtSecurityNo.Text, txtSecurityDt.Text, TxtCustCode.Text, TxtCustName.Text, TxtCustDcNo.Text,
        //           TxtCustDcDate.Text, TxtBillNo.Text, TxtBillDate.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(),
        //           "InsertBRCode", DtAllocate, CmbMaterialType.Text, DtAllocate7, imgbyte);
        //                // dt = BL.BRgeneration("InsertBRCode", BRCode, imgbyte);
        //            }
        //        }

        //    }
        //}
        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "GateInward":

                        SW.SWComSearch("select a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate from ViwPndGateInward a where a.VendorType in('Customer','Sales Return') and a.LocationCode='" + TxtLocationCode.Text + "' and a.AccYear='" + MdlAuto.StrAccYearNew + "' ", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
                        break;

                    case "Item":

                        if (CmbGrnType.Text == "With Part")
                        {
                            SW.SWComSearch("Select a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo,PartCode,InwardQty from tbl_custgateinward a,Viwitemdetails b,Tbl_GateInward c where a.itemcode=b.itemCode and a.InwardNo=c.inwardNo and c.VendorType='Customer' and VType='With Part' and a.InwardNo='" + txtSecurityNo.Text+ "'", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "PartCode", "Part Code", "InwardQty", "Inward Qty ", "", "", "", 0, "");                        
                        }
                        else if (CmbGrnType.Text == "Without Part")
                        {
                            SW.SWComSearch("Select a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo,InwardQty from tbl_custgateinward a,Viwitemdetails b,Tbl_GateInward c where a.itemcode=b.itemCode and a.InwardNo=c.inwardNo and c.VendorType='Customer' and VType='Without Part' and a.InwardNo='" + txtSecurityNo.Text + "'", "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "InwardQty", "Inward Qty ", "", "", "", "", "", 0, "");
                        }
                        else if (CmbGrnType.Text == "Sales Return")
                        {
                            SW.SWComSearch("Select a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo,PartCode,InwardQty from tbl_custgateinward a,Viwitemdetails b,Tbl_GateInward c where a.itemcode=b.itemCode and a.InwardNo=c.inwardNo and c.VendorType='Sales Return' and a.InwardNo='" + txtSecurityNo.Text + "'", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "PartCode", "Part Code", "InwardQty", "Inward Qty ", "", "", "", 0, "");                        
                        }
                       // SW.SWComSearch("select a.ItemCode,b.ItemName,b.UOM,b.CustomerPartNo from Tbl_CustItemDt a,Tbl_ItemHd b where a.ItemCode=b.ItemCode", "Item", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");                        
                        break;

                    case "Part":
                        string Material = Convert.ToString(GrdCustGrn.CurrentRow.Cells[0].Value);
                        SW.SWComSearch("select distinct A.PartCode,B.ItemName,b.CustomerPartNo from Tbl_BOMDt A,Tbl_ItemHd B where A.PartCode=B.ItemCode and A.MaterialCode='" + Material + "'", "Part", "A.PartCode", "B.ItemName", this, "where", "Part Code", "Part Name", "Desc", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "GRN":
                        SW.SWComSearch("select GrnNo,GrnDate,CustomerCode,CustomerName from Tbl_CustGrnHd ", "GRN", "GrnNo", "GrnDate", this, "", "GRN No", "GRN Date", "Desc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "BinNo":
                       // SW.SWComSearch("select distinct A.BinNo  from Tbl_BinMaster A where 1=1", "BinNo", "A.BinNo", "", this, "where", "Bin No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //break;
                        //if (DtData7.Rows.Count >= 1)
                        //{
                        //    string a = "";
                        //    for (int i = 0; i < DtData7.Rows.Count; i++)
                        //    {
                        //        if (a == "")
                        //        {
                        //            a = "'" + DtData7.Rows[i]["BinNo"].ToString() + "'";
                        //        }
                        //        else
                        //        {
                        //            a = a + "," + "'" + DtData7.Rows[i]["BinNo"].ToString() + "'";
                        //        }
                        //    }

                        //    SW.SWComSearch("select distinct A.BinNo  from Tbl_BinMaster A where A.BinNo not in (" + a + ") and a.BinNo not in (select BinNo from ViwPndBin b where a.BinNo=b.BinNo and b.Qty>0)", "BinNo", "A.BinNo", "", this, "where", "Lot No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else
                        //{

                        //    SW.SWComSearch("select distinct A.BinNo  from Tbl_BinMaster A where A.BinNo not in (select BinNo from ViwPndBin b where a.BinNo=b.BinNo and b.Qty>0)", "BinNo", "A.BinNo", "", this, "where", "Lot No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //break;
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

                        string LocCode, LocName;
                        LocCode = TxtLocationCode.Text;
                        LocName = TxtLocationName.Text;
                        SW.SWCntrlsClear(this);
                        GrdCustGrn.Rows.Clear();
                        TxtLocationCode.Text = LocCode;
                        TxtLocationName.Text = LocName;
                        CodeGen();
                        TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                        break;
                    //case "BinNo":

                    //    int RowCount5 = GrdLot.RowCount;
                    //    if ((GrdLot.CurrentCell.RowIndex + 1) == RowCount5)
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdLot, FrmView.listvar, 1))
                    //        {
                    //            GrdLot.Rows.Add();
                    //            GrdLot.Rows[RowCount5 - 1].Cells[1].Value = FrmView.listvar;
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Bin No Already Exists", SW.strCompanyName);
                    //        }
                    //    }
                    //    else
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdLot, FrmView.listvar, 1))
                    //        {
                    //            GrdLot.CurrentRow.Cells[1].Value = FrmView.listvar;

                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Bin No Already Exists", SW.strCompanyName);
                    //        }
                    //    }

                    //    break;


                    case "GateInward":

                        //checklock(FrmView.listvar);
                        //if (Check(FrmView.listvar) == false)
                        //{
                        //    DataTable dt1 = new DataTable();

                        //    DataTable FlagDt = new DataTable();
                        //    dt1 = BL.Autolock("SelectSupGrn", FlagDt, "", FrmView.listvar);
                        //    string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", FrmView.listvar, "Type", "Supplier GRN");
                        //    if (flag == "1")
                        //    {
                        //        string RevisionDate = SW.SWGet_NameTwo("EntryDate", "tbl_pending", "TransNo", FrmView.listvar, "Type", "Supplier GRN");
                        //        DateTime RevDate = Convert.ToDateTime(RevisionDate);
                        //        if (RepeatedCheck(RevDate) == false)
                        //        {
                        //            MessageBox.Show("This Inward No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                        //            return;
                        //        }
                        //        else
                        //        {
                        //            txtSecurityNo.Text = FrmView.listvar;
                        //            txtSecurityDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        //            TxtCustCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                        //            TxtCustName.Text = FrmView.ListSubVar1;
                        //            TxtCustDcNo.Text = FrmView.ListSubVar2;
                        //            if (FrmView.ListSubVar3 == "")
                        //            {
                        //                TxtCustDcDate.Text = "";
                        //            }
                        //            else
                        //            {
                        //                TxtCustDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
                        //            }
                        //            TxtBillNo.Text = FrmView.ListSubVar4;
                        //            if (FrmView.ListSubVar5 == "")
                        //            {
                        //                TxtBillDate.Text = "";
                        //            }
                        //            else
                        //            {
                        //                TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar5).ToString("dd/MM/yyyy");
                        //            }

                        //            GrdCustGrn.Rows.Clear();
                        //            DtData.Rows.Clear();
                        //        }
                        //    }
                        //    else
                        //    {
                        //        MessageBox.Show("This Inward No" + " " + FrmView.listvar + "is Blocked", SW.strCompanyName);
                        //        return;
                        //    }
                        //}
                        //else
                        //{
                        //    txtSecurityNo.Text = FrmView.listvar;
                        //    txtSecurityDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        //    TxtCustCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                        //    TxtCustName.Text = FrmView.ListSubVar1;
                        //    TxtCustDcNo.Text = FrmView.ListSubVar2;
                        //    if (FrmView.ListSubVar3 == "")
                        //    {
                        //        TxtCustDcDate.Text = "";
                        //    }
                        //    else
                        //    {
                        //        TxtCustDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
                        //    }
                        //    TxtBillNo.Text = FrmView.ListSubVar4;
                        //    if (FrmView.ListSubVar5 == "")
                        //    {
                        //        TxtBillDate.Text = "";
                        //    }
                        //    else
                        //    {
                        //        TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar5).ToString("dd/MM/yyyy");
                        //    }
                        //    GrdCustGrn.Rows.Clear();
                        //    DtData.Rows.Clear();
                        //}

                        txtSecurityNo.Text = FrmView.listvar;
                        txtSecurityDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtCustCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                        TxtCustName.Text = FrmView.ListSubVar1;
                        TxtCustDcNo.Text = FrmView.ListSubVar2;
                        if (FrmView.ListSubVar3 == "")
                        {
                            TxtCustDcDate.Text = "";
                        }
                        else
                        {
                            TxtCustDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
                        }
                        TxtBillNo.Text = FrmView.ListSubVar4;
                        if (FrmView.ListSubVar5 == "")
                        {
                            TxtBillDate.Text = "";
                        }
                        else
                        {
                            TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar5).ToString("dd/MM/yyyy");
                        }
                        GrdCustGrn.Rows.Clear();
                        DtData.Rows.Clear();
                        break;

                    case "Item":

                        int RowCount = GrdCustGrn.RowCount;
                       
                            if ((GrdCustGrn.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdCustGrn, FrmView.listvar, 0))
                                {
                                    GrdCustGrn.Rows.Add();
                                    GrdCustGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                    GrdCustGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                    GrdCustGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar3;
                                    GrdCustGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar4;
                                    GrdCustGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar4;                                  
                                    GrdCustGrn.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar1;
                                    //GrdCustGrn.Rows[RowCount - 1].Cells[2].Selected = true;
                                    //GrdCustGrn.CurrentCell = GrdCustGrn.Rows[RowCount - 1].Cells[2];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                                }
                            }
                            else
                            {
                                if (SW.SWGridCheckReapted(GrdCustGrn, FrmView.listvar, 0))
                                {
                                    GrdCustGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                    GrdCustGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                    GrdCustGrn.CurrentRow.Cells[2].Value= FrmView.ListSubVar3;
                                    GrdCustGrn.CurrentRow.Cells[3].Value= FrmView.ListSubVar4;
                                    GrdCustGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar4;
                                    GrdCustGrn.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                                    //GrdCustGrn.CurrentRow.Cells[2].Selected = true;
                                    //GrdCustGrn.CurrentCell = GrdCustGrn.CurrentRow.Cells[2];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                                }
                            }
                       
                        break;


                    case "Item1":

                        int RowCount1 = GrdCustGrn.RowCount;

                        if ((GrdCustGrn.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdCustGrn, FrmView.listvar, 0))
                            {
                                GrdCustGrn.Rows.Add();
                                GrdCustGrn.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                                GrdCustGrn.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;
                               // GrdCustGrn.Rows[RowCount1 - 1].Cells[2].Value = FrmView.ListSubVar3;
                                GrdCustGrn.Rows[RowCount1 - 1].Cells[3].Value = FrmView.ListSubVar3;
                                GrdCustGrn.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar3;
                                GrdCustGrn.Rows[RowCount1 - 1].Cells[6].Value = FrmView.ListSubVar1;
                                //GrdCustGrn.Rows[RowCount - 1].Cells[2].Selected = true;
                                //GrdCustGrn.CurrentCell = GrdCustGrn.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdCustGrn, FrmView.listvar, 0))
                            {
                                GrdCustGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdCustGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                               // GrdCustGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar3;
                                GrdCustGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar3;
                                GrdCustGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                                GrdCustGrn.CurrentRow.Cells[6].Value = FrmView.ListSubVar1;
                                //GrdCustGrn.CurrentRow.Cells[2].Selected = true;
                                //GrdCustGrn.CurrentCell = GrdCustGrn.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }

                        break;

                    case "Part":
                        RowCount = GrdCustGrn.RowCount;
                        if ((GrdCustGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            GrdCustGrn.Rows.Add();
                            GrdCustGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                            //GrdCustGrn.Rows[RowCount - 1].Cells[3].Selected = true;
                            //GrdCustGrn.CurrentCell = GrdCustGrn.Rows[RowCount - 1].Cells[3];
                        }
                        else
                        {
                            GrdCustGrn.CurrentRow.Cells[2].Value = FrmView.listvar;
                            //GrdCustGrn.CurrentRow.Cells[3].Selected = true;
                            //GrdCustGrn.CurrentCell = GrdCustGrn.CurrentRow.Cells[3];
                        }
                        break;

                    case "GRN":
                        TxtSGRNNo.Text = FrmView.listvar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool Holidays(DateTime startDate, DateTime endDate)
        {
            bool flag = true;
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();
            DataTable dt2 = new DataTable();
            var testDate = startDate;
            switch (testDate.DayOfWeek)
            {
                case DayOfWeek.Sunday:
                    flag = false;
                    break;

                case DayOfWeek.Saturday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count = dt.Rows.Count;
                    if (count != 0)
                    {
                        flag = false;
                        return false;
                    }
                    dt1 = BL.Autolock("CheckNonworkSat", dt2, Convert.ToString(testDate), "");
                    int count2 = dt1.Rows.Count;
                    if (count2 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;

                case DayOfWeek.Friday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count1 = dt.Rows.Count;
                    if (count1 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;

                case DayOfWeek.Thursday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count3 = dt.Rows.Count;
                    if (count3 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;

                case DayOfWeek.Wednesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count4 = dt.Rows.Count;
                    if (count4 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;

                case DayOfWeek.Tuesday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count5 = dt.Rows.Count;
                    if (count5 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;

                case DayOfWeek.Monday:
                    dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate), "");
                    int count6 = dt.Rows.Count;
                    if (count6 != 0)
                    {
                        flag = false;
                        return false;
                    }
                    break;
            }
            return flag;
        }

        private bool Check(string GrnNo)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            DateTime GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_GateInward", "InwardNo", GrnNo));
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {
                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }
                }
            }
            return Check;
        }

        private bool RepeatedCheck(DateTime GrnDate)
        {
            bool Check = true;
            int totaldays = 0, totalhours = 0;
            //DateTime GrnDate = Convert.ToDateTime(SW.SWGet_Name("EntryDate", "Tbl_SCGrnHd", "SCGrnNo", GrnNo));
            DateTime CurrentDate = SW.SWDateNow();
            TimeSpan diff = CurrentDate - GrnDate;
            int days = diff.Days;
            for (var i = 0; i <= days; i++)
            {
                DateTime testDate = GrnDate.AddDays(i);
                if (Holidays(testDate, CurrentDate) == true)
                {
                    totalhours = totaldays * 24;
                    totaldays++;
                    if (totalhours == 120)
                    {
                        if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy")) == Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
                        {
                            if (GrnDate.TimeOfDay <= CurrentDate.TimeOfDay)
                            {
                                Check = false;
                                return Check;
                            }
                        }
                        else
                        {
                            Check = false;
                            return Check;
                        }
                    }
                }
            }
            return Check;
        }

        private void checklock(string Code)
        {
            DataTable Dt = new DataTable();
            DataTable LockDt = new DataTable();
            Dt = BL.Autolock("PendingGateinward", LockDt, MdlAuto.StrAccYear, Code);
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    if (Check(Dt.Rows[i]["InwardNo"].ToString()) == false)
                    {
                        DataTable dt1 = new DataTable();
                        DataTable FlagDt = new DataTable();
                        dt1 = BL.Autolock("SelectCustGrn", LockDt, "", Convert.ToString(Dt.Rows[i]["InwardNo"].ToString()));
                        string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", Dt.Rows[i]["InwardNo"].ToString(), "Type", "Customer GRN");
                        if (flag == "1")
                        {
                            string RevisionDate = SW.SWGet_NameTwo("EntryDate", "tbl_pending", "TransNo", Dt.Rows[i]["InwardNo"].ToString(), "Type", "Customer GRN");
                            DateTime RevDate = Convert.ToDateTime(RevisionDate);
                            if (RepeatedCheck(RevDate) == false)
                            {
                                dt1 = BL.Autolock("UpdateCustGrn", LockDt, Dt.Rows[i]["InwardNo"].ToString(), "");
                            }
                            else
                            {

                            }
                        }
                        else
                        {
                            DRow6 = DtData6.NewRow();
                            DRow6["Type"] = "Supplier GRN";
                            DRow6["TransactionNo"] = Dt.Rows[i]["InwardNo"].ToString();
                            DRow6["TransactionDate"] = Dt.Rows[i]["InwardDate"];
                            DRow6["CustomerCode"] = Dt.Rows[i]["VendorCode"];
                            DRow6["ItemCode"] = "";
                            DRow6["Flag"] = 0;
                            DRow6["SINO"] = Convert.ToInt32(i + 1);
                            DtData6.Rows.Add(DRow6);
                            DtAllocate6 = DtData6;
                        }
                    }
                }

                Dt = BL.Autolock("SupGrnInsert", DtAllocate6, Code, "");
                DtData6.Rows.Clear();
                DtAllocate6.Rows.Clear();
            }
        }

        public void DisplayHeaderTable(String GoodsReceiptNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.CustGrnSelect("SelectHd", GoodsReceiptNo, "", "", "", "", "", "");

                if (DS.Tables[0].Rows.Count == 0)
                {
                    MessageBox.Show("Grn moved to CustomerInspection");
                }
                else
                {
                    if (DS.Tables[0].Rows.Count > 0)
                    {
                        TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                        TxtLocationName.Text = DS.Tables[0].Rows[0]["LocationName"].ToString();
                        string[] no = GoodsReceiptNo.Split('/');
                        TxtGRNNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        if (Convert.ToString(DS.Tables[0].Rows[0]["GrnDate"]) == "")
                        {
                            TxtGRNDate.Text = "";
                        }
                        else
                        {
                            TxtGRNDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["GrnDate"]).ToString("dd/MM/yyyy");
                        }
                        string Time = Convert.ToDateTime(DS.Tables[0].Rows[0]["EntryDate"].ToString()).ToString("hh:mm tt");
                        if (Time == "12:00 AM")
                        {
                            TxtGRNTime.Text = "";
                        }
                        else
                        {
                            TxtGRNTime.Text = Time;
                        }
                        TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                        CmbGrnType.Text = DS.Tables[0].Rows[0]["GrnType"].ToString();
                        txtSecurityNo.Text = DS.Tables[0].Rows[0]["SecurityNo"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[0]["SecurityDate"]) == "")
                        {
                            txtSecurityDt.Text = "";
                        }
                        else
                        {
                            txtSecurityDt.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["SecurityDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtCustCode.Text = DS.Tables[0].Rows[0]["CustomerCode"].ToString();
                        TxtCustName.Text = DS.Tables[0].Rows[0]["CustomerName"].ToString();
                        TxtCustDcNo.Text = DS.Tables[0].Rows[0]["DcNo"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[0]["DcDate"]) == "")
                        {
                            TxtCustDcDate.Text = "";
                        }
                        else
                        {
                            TxtCustDcDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtBillNo.Text = DS.Tables[0].Rows[0]["BillNo"].ToString();
                        if (Convert.ToString(DS.Tables[0].Rows[0]["BillDate"]) == "")
                        {
                            TxtBillDate.Text = "";
                        }
                        else
                        {
                            TxtBillDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                        TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                        CmbMaterialType.Text = DS.Tables[0].Rows[0]["MaterialType"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtBinTable(String GoodsReceiptNo)
        {
            //try
            //{
            //    DtData7 = BL.CustGrnDelete("SelectBinDt", GoodsReceiptNo, "", "", "", "", "", "");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        public void DisplayDtTable(String GoodsReceiptNo)
        {
            try
            {
                GrdCustGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.CustGrnSelect("SelectDt", GoodsReceiptNo, "", "", "", "", "", "");
               

                int row = DS.Tables[0].Rows.Count;
                if (row == 0)
                {
                    MessageBox.Show("Grn moved to CustomerInspection");
                }
                else
                {
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdCustGrn.Rows.Add();
                            GrdCustGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                            GrdCustGrn.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                            GrdCustGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["PartCode"].ToString();
                            GrdCustGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["AdvisedQty"].ToString();
                            GrdCustGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
                            GrdCustGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["ShortageQty"].ToString();
                            GrdCustGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                            GrdCustGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void FrmCustGrn_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Customer GRN");
                //label24.Visible = false;
                //TxtUnit.Visible = false;
                SW.SWGridColor(GrdOperation);
                SW.SWGridColor(GrdCustGrn);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWRowHeaderNo(GrdCustGrn);
                GrdCustGrn.Enabled = true;
                DTP1.Value = DateTime.Now;
                SW.SWFormButtonStatus(this, "");
                TxtCustCode.Focus();
                TxtGRNNo.ReadOnly = true;
                CodeGen();
                FillGrid();
                DTP1.Value = DateTime.Now;
                TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                TxtLocationCode.Focus();

                DtData6.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
                DtData6.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Flag", typeof(int)));
                DtData6.Columns.Add(new DataColumn("EntryDate", typeof(DateTime)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));

                DtData7.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("LotQty", typeof(double)));
                DtData7.Columns.Add(new DataColumn("LotNo", typeof(String)));
               // DtData7.Columns.Add(new DataColumn("BarCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                 LotSerialNoGeneration();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
   
       
        private void FrmCustGrn_KeyPress(object sender, KeyPressEventArgs e)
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
        
        private void GrdCustGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustGrn, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdCustGrn.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                        FrmV.Show(this);
                    }
                    //else if (GrdCustGrn.CurrentCell.ColumnIndex == 2)
                    //{
                    //    Callsearch("Part");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                    //    FrmV.Show(this);
                    //}
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdCustGrn.RowCount > 1)
                    {
                        SW.STRowDelete(GrdCustGrn);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustGrn.Rows.Insert(GrdCustGrn.CurrentRow.Index, DataGrid);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LotSerialNoGeneration()
        {
            DataTable Dt = new DataTable();
            Dt = BL.GetMaxLotNoSOP();
            Max_Lot = Convert.ToInt32(Dt.Rows[0]["SlNo"].ToString());
        }
        private void GrdCustGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdCustGrn.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                    FrmV.ShowDialog(this);
                }
                //if (GrdCustGrn.CurrentCell.ColumnIndex == 2)
                //{
                //    Callsearch("Part");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                //    FrmV.ShowDialog(this);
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
       
        private void GrdCustGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                double AdvQty = 0.0, RecQty = 0.0;
                if (GrdCustGrn.CurrentCell.ColumnIndex == 0 || GrdCustGrn.CurrentCell.ColumnIndex == 2)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdCustGrn.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                    LblRowIns.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                    LblRowIns.Visible = false;
                }
                if (GrdCustGrn.CurrentCell.ColumnIndex == 3 || GrdCustGrn.CurrentCell.ColumnIndex == 4 || GrdCustGrn.CurrentCell.ColumnIndex == 5)
                {
                    for (int i = 0; i <= GrdCustGrn.Rows.Count - 1; i++)
                    {
                        AdvQty = Convert.ToDouble(GrdCustGrn.Rows[i].Cells[3].Value);
                        RecQty = Convert.ToDouble(GrdCustGrn.Rows[i].Cells[4].Value);

                        GrdCustGrn.Rows[i].Cells[5].Value = Convert.ToDouble(AdvQty - RecQty);

                        if (RecQty > AdvQty)
                        {
                            MessageBox.Show("Available Qty -->" + AdvQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            GrdCustGrn.Rows[i].Cells[4].Value = "0.0";
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtGRNNo.Text != "")
                {
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (SW.ChkRepeatData("Tbl_CustGrnHd", "GoodsReceiptNo", TxtGRNNo.Text + "/" + TxtAccYear.Text) == false)
                        {
                            TxtGRNNo.Text = "";
                            TxtGRNNo.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustGrn_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                SW.SetFunctionalrights("Stores", "Customer GRN");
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

        private void FrmCustGrn_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsStores", "Parent", "Goods Receipt Note (Customer)", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsStores", "Parent", "Goods Receipt Note (Customer)", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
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
                    if (SW.ChkRepeatData("Tbl_CustGrnHd", "GrnNo", Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + "/" + TxtAccYear.Text)))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        if (SW.ChkReverseData("This GRN No", "Tbl_CustInspHd", "GRNNo",TxtLocationCode.Text + TxtGRNNo.Text + "/" + TxtAccYear.Text, "", "", "Customer Receiving Inspection") == false)
                        {
                            return;
                        }
                    }                 
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdCustGrn))
          
                    {

                        if (ChkLotInnerQty() == false)
                        {
                            return;
                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            SW.SWFormButtonStatus(this, StrAction);
                            StrAction = "Save";
                            BtnSubmit.Text = "&Submit";
                            GrdCustGrn.Rows.Clear();
                            SW.SWCntrlsClear(this);
                            DtData.Rows.Clear();
                            FillGrid();
                            SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                            CodeGen();

                            TxtLocationCode.Focus();                         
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
            GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.CustGrnSelect("Fill", "", "", "", "", "", "",MdlAuto.StrAccYear);
            int row = DS.Tables[0].Rows.Count;
            if (row>0)
            {
               for(int i=0;i<row;i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                }
               SW.SWRowHeaderNo(GrdOperation);
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Customer GRN");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                   
                    GrdCustGrn.Rows.Clear();
                    DtData7.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    //FillGrid();
                    CmbMaterialType.SelectedIndex = -1;
                    TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    LotSerialNoGeneration();
                    TxtCustCode.Focus();
                    GrdLot.Rows.Clear();
                    PnlLot.Visible = false;
                    PnlLot.SendToBack();
                    TxtGRNNo.Focus();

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
                TxtSGRNNo.Clear();
                FillGrid();
                TxtSGRNNo.Focus();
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
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Customer GRN");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        TxtGRNNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplayDtBinTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        TbCustGrn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbCustGrn.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {                                                  
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Customer GRN");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allow", CompanyName);
                            return;
                        }
                        //if (SW.ChkReverseData("This GRN No", "Tbl_CustRecInspHd", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "Customer Receiving Inspection"))
                        //{
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.CustGrnDelete("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "", "", "", "");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSGRNNo.Clear();
                                    FillGrid();
                                }
                                else
                                {
                                    MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                }
                            }
                        //}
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

        private void TbCustGrn_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCustGrn.SelectedTab.Text == "Edit")
                {                   
                    GrdCustGrn.Rows.Clear();
                    DtData7.Rows.Clear();
                    GrdLot.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtGRNNo.ReadOnly = true;
                    //CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdCustGrn.Rows.Clear(); DtData7.Rows.Clear();
                        GrdLot.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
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

        private void GrdCustGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCustGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustGrn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdCustGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdCustGrn.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                        FrmV.Show(this);
                    }
                    //else if (GrdCustGrn.CurrentCell.ColumnIndex == 2)
                    //{
                    //    Callsearch("Part");
                    //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                    //    FrmV.Show(this);
                    //}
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                FrmV.ShowDialog(this);
                CodeGen();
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
                LblHp.Visible = true;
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
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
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
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                    CodeGen();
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CmbGrnType.Text = "With Part";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSecurityNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("GateInward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSecurityNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSecurityNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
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

        private void txtSecurityNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GateInward");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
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

        private void txtSecurityNo_Leave(object sender, EventArgs e)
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

        private void CmbGrnType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbGrnType.Text == "Without Part")
            {
                GrdCustGrn.Columns[2].Visible = false;
            }
            else
            {
                GrdCustGrn.Columns[2].Visible = true;
            }
        }

        private void TxtSGRNNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("GRN");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("GRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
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

        private void TxtSGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("GRN");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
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

        private void TxtSGRNNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                GrdOperation.Rows.Clear();
                if (TxtSGRNNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.CustGrnSelect("SelectHd", FrmView.listvar, "", "", "", "", "", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");
                            GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["CustomerCode"].ToString();
                            GrdOperation.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["CustomerName"].ToString();
                        }
                        SW.SWRowHeaderNo(GrdOperation);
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

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void TxtGRNDate_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtGRNDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdCustGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCustGrn.CurrentCell.ColumnIndex == 7)
            {
                if (Convert.ToDouble(GrdCustGrn.CurrentRow.Cells[3].Value) != 0.00)
                {
                    LotNoRequired();
                }
                else
                {
                    MessageBox.Show("Advised Quantity should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
        }
        private bool ChkInnerData1(DataTable DataTab, String st, string RetCode)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdCustGrn.CurrentRow.Cells[4].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData7")
                {
                    GrdLot.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData7.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + TxtGRNNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData7.Rows[inti]["ItemCode"].ToString() == RetCode)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

        public void LotNoRequired()
        {

            string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdCustGrn.CurrentRow.Cells[0].Value));
            if (a == "Yes")
            {
                // if(Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)=SW.SWGet_Name("LotNoRequired","Tbl_ItemHd","ItemCode",Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
                // if (GrdSupGrn.CurrentCell.ColumnIndex == 9)
                {

                    PnlLot.Visible = true;
                    PnlLot.BringToFront();
                    TxtLotItemCode.Text = Convert.ToString(GrdCustGrn.CurrentRow.Cells[0].Value);
                    TxtlotItemName.Text = Convert.ToString(GrdCustGrn.CurrentRow.Cells[1].Value);
                    TxtLotQty.Text = Convert.ToString(GrdCustGrn.CurrentRow.Cells[4].Value);

                    //if (DtData7.Rows.Count >= 0)
                    //{
                    //    FillLotGrid(DtData7, "DtData7");
                    //}
                    if (ChkInnerData1(DtData7, "DtData7", TxtLotItemCode.Text) == true)
                    {
                        FillLotGrid(DtData7, "DtData7");
                    }
                }
                //else
                //{
                //    PnlLot.Visible = false;
                //    PnlLot.SendToBack();
                //    TxtLotItemCode.Clear();
                //    TxtlotItemName.Clear();
                //    TxtLotQty.Clear();

                //}
            }
            else
            {
                return;
            }

        }

        private void FillLotGrid(DataTable DataTab7, string st)
        {
            try
            {
                if (Convert.ToString(GrdCustGrn.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab7.ToString();
                    if (st == "DtData7")
                    {
                        GrdLot.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab7.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData7.Rows[intj - 1]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGRNNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData7.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdCustGrn.CurrentRow.Cells[0].Value)))
                            //if ((DtData7.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdLot.Rows.Add();
                                GrdLot.Rows[intr].Cells[0].Value = DataTab7.Rows[inti]["LotQty"].ToString();
                                GrdLot.Rows[intr].Cells[1].Value = DataTab7.Rows[inti]["LotNo"].ToString();
                                //GrdLot.Rows[intr].Cells[2].Value = DataTab7.Rows[inti]["BarCode"].ToString();
                                intr = intr + 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdLot);
                        // POTotalQty();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btnLotOk_Click(object sender, EventArgs e)
        {
            string ItemType = "";

            if (txtLottotal.Text=="")
            {
                txtLottotal.Text = "0";
            }
            if ((Convert.ToDouble(TxtLotQty.Text) != Convert.ToDouble(txtLottotal.Text)))
            {
                MessageBox.Show("Advised Qty and Total Qty Not equal ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                //GrdInnGRN.Rows.Clear();
                return;
            }
            InnerDataDelLot(DtData7);
            ReadLotTable();
            PnlLot.Visible = false;
        }
        private void InnerDataDelLot(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData7.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData7.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdCustGrn.CurrentRow.Cells[0].Value)))
                        //if ((DtData7.Rows[j - 1]["GrnNo"].ToString() == InvNo.ToString()))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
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
        int Max_Lot = 0;
        public void ReadLotTable()
        {
            if (SW.SWGridValidate(GrdLot))
            {
                InnerDataDelLot(DtData7);
                for (int i = 0; i < GrdLot.RowCount - 1; i++)
                {

                  //  Max_Lot = Max_Lot + 1;
                    //if (Convert.ToBoolean(GrdLot.Rows[i].Cells[11].Value) == true)
                    //{
                    int SINo;
                    SINo = SW.SWGetMaxCode("Tbl_CustGrnLot", "SINo", "", "", "", "");
                   // string aa = Convert.ToString(string.Format("{0:D5}", Max_Lot));
                    string a = SW.SWDateNow().ToString("yyyy").Substring(2, 2);
                 //   string BarCode;
                   // BarCode = Convert.ToString("C" + TxtLocationCode.Text + "" + a + "" + TxtGRNNo.Text);

                    DRow7 = DtData7.NewRow();
                    DRow7["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGRNNo.Text + '/' + TxtAccYear.Text);
                    DRow7["LotQty"] = Convert.ToDouble(GrdLot.Rows[i].Cells[0].Value);
                    DRow7["LotNo"] = Convert.ToString(GrdLot.Rows[i].Cells[1].Value);
                 //   DRow7["BarCode"] = BarCode.ToString();
                    DRow7["SINo"] = Convert.ToInt32(i + 1);
                    DRow7["ItemCode"] = TxtLotItemCode.Text;
                    DtData7.Rows.Add(DRow7);
                    DtAllocate7 = DtData7;
                    //GrnNo1();
                    //}
                }

            }
            else
            {
                return;
            }
        }

        public void LotQty()
        {
            double LotAdvQty = 0.00, LotTotQty = 0.00, LotQuantity = 0.00, LotQuantity1 = 0.00;

            for (int i = 0; i < GrdLot.Rows.Count; i++)
            {
                LotQuantity = Convert.ToDouble(GrdLot.Rows[i].Cells[0].Value);
                LotQuantity1 = LotQuantity1 + LotQuantity;

            }
            txtLottotal.Text = LotQuantity1.ToString();

        }

        private void GrdLot_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void GrdLot_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if ((int)e.KeyCode == (int)Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdLot, 0, 13);
            //    }
            //    else if ((int)e.KeyCode == (int)Keys.F2)
            //    {
            //        SW.STRowDelete(GrdLot);
            //    }
            //    else if ((int)e.KeyCode == (int)Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdLot.Rows.Insert(GrdLot.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdLot);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLot, 0, 13);
                }
                //if ((int)e.KeyCode == keyCode)
                //{
                //    if (GrdLot.CurrentCell.ColumnIndex == 1)
                //    {
                //        Callsearch("BinNo");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
                //        FrmV.Show(this);
                //    }
                //    else
                //    {
                //        e.SuppressKeyPress = false;
                //    }
                //}
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdLot.RowCount > 1)
                    {
                        SW.STRowDelete(GrdLot);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdLot.Rows.Insert(GrdLot.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdLot);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdLot_Leave(object sender, EventArgs e)
        {
            LotQty();
        }

        private void GrdLot_Validated(object sender, EventArgs e)
        {
            LotQty();
        }

        private void btnLotCancel_Click(object sender, EventArgs e)
        {
            GrdLot.Rows.Clear();
            PnlLot.Visible = false;
            PnlLot.SendToBack();
        }

        private void GrdLot_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdLot.CurrentCell.ColumnIndex == 1)
            //    {
            //        Callsearch("BinNo");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
            //        FrmV.ShowDialog(this);
            //    }

            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void GrdLot_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (GrdLot.CurrentCell.ColumnIndex == 1)
            //        {
            //            Callsearch("BinNo");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Customer)");
            //            FrmV.Show(this);
            //        }

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        //private void LotSerialNoGeneration()
        //{
        //    DataTable Dt = new DataTable();
        //    Dt = BL.GetMaxLotNoSOP();
        //    Max_Lot = Convert.ToInt32(Dt.Rows[0]["SlNo"].ToString());
        //}
    }
}