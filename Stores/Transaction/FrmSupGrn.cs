using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Data.OleDb;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;
 
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class FrmSupGrn : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "";
        int IncNo,Maincode;
        String GateinwardApplicable = "";
        int Max_Lot = 0;
        ReportDocument RptOut = new ReportDocument();
        
        DataTable dt = new DataTable();

        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtDataTool = new DataTable();
 
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataTable DtAllocateTool = new DataTable();
        DataRow DRow1 = null;
        DataRow DRow2 = null;
        DataRow DRow3 = null;
        DataRow DRow4 = null;
        DataRow DRow5 = null;
        DataRow DRow6 = null;
        DataRow DRow7 = null;
        DataRow DRowTool = null;

        public FrmSupGrn()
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
                    IncNo = SW.SWGetMaxCode("Tbl_SupGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtGrnNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtGrnDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGrnDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    txtSecurityNo.Focus();
                    String Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
                    if (Gateinward == "Yes")
                    {
                        CmbPoType.Text = "With PO";
                        GrdSupGrn.Columns["LotNo"].Visible = true;
                    }
                    else if (Gateinward == "No")
                    {
                        CmbPoType.Text = "WithOut PO";
                        GrdSupGrn.Columns["LotNo"].Visible = false;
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
                    IncNo = SW.SWGetMaxCode("Tbl_SupGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtGrnNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGrnDate.Text = "";
                        MessageBox.Show("Grn Date Should be Within the Accounting Year");
                    }
                    
                    TxtSupCode.Focus();
                }
            }
        }

        private void InsertTable(string FlagType)
        {
            byte[] imgbyte1 = null;
            if (StrAction == "Save")
            {
                CodeGenNew();
            }

            DataTable DtInsert = new DataTable();
             for (int i = 0; i < GrdSupGrn.RowCount - 1; i++)
            {
             
                //DataTable dt = new DataTable();
                //dt.Rows.Clear();               
                //string BarCode;
                //BarCode = Convert.ToString("G" + TxtLocationCode.Text + "" + TxtGrnNo.Text + "" + TxtAccYear.Text.Substring(7,2) + "" + (GrdLot.Rows[i].Cells[1].Value));
               
                string  Inc="Swot";
                using
                     (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                {

                    var rslt = SW.GenerateBarCode(500, 200, Inc);
                    rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                    imgbyte1 = ms.ToArray();
                }
                //String sLotNo = Convert.ToString(GrdSupGrn.Rows[i].Cells[10].Value);
                //String chkLotNo;
                //if (sLotNo == "True")
                //{
                //    chkLotNo = "1";
                //}
                //else
                //{
                //    chkLotNo = "0";
                //}
                DRow1 = DtData1.NewRow();
                DRow1["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                DRow1["ItemCode"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);               
                DRow1["PndQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                DRow1["DcQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value);
                DRow1["ReceivedQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value);
                DRow1["ShortageQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[6].Value);               
                DRow1["Uom"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[7].Value);
                DRow1["PurchaseUOM"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[8].Value);
                DRow1["ConversionQty"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[9].Value);
                DRow1["Rate"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[11].Value);
                DRow1["Value"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[12].Value);
                DRow1["ExpiryDate"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[13].Value);
                DRow1["Remarks"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[14].Value);
               // DRow1["LotNo"] = Convert.ToDouble(chkLotNo);
                DRow1["SlNo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
            
            
             DtAllocate1 = DtData1;
             DtAllocate2 = DtData2;
             DtAllocate3 = DtData3;
             DtAllocate4 = DtData4;
             DtAllocate5 = DtData5;
             DtAllocate7 = DtData7;
             DtAllocateTool = DtDataTool;
            

            DtInsert = BL.SupGrn(Convert.ToString(TxtLocationCode.Text+""+ TxtGrnNo.Text + "/"+ TxtAccYear.Text),TxtGrnDate.Text,TxtGrnNo.Text,TxtAccYear.Text,TxtSupCode.Text,TxtSupName.Text,
            TxtDcNo.Text,TxtDcDate.Text,TxtBillNo.Text, TxtBillDate.Text, SWOT_MFG.MdlAuto.StrUserName,
            SW.SWDateNow(), FlagType, TxtLocationCode.Text, TxtLocationName.Text, CmbPoType.Text, DtAllocate1, DtAllocate2, DtAllocate3,
            DtAllocate4, DtAllocate5, txtSecurityNo.Text, txtSecurityDt.Text, TxtGRNValue.Text, DtAllocate7, imgbyte1, DtAllocateTool, TxtEwabillNo.Text, TxtWayBillDate.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);            
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                String com = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                MessageBox.Show("Grn No" +" "+ Convert.ToString(TxtGrnNo.Text)+" "+ "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    FrmRptView frmrep1 = new FrmRptView("Reports\\GRNSupplierTran.rpt", ("({Tbl_SupGrnHd.GrnNo} = '") + com + "')", "Bt", "", "", 0, "");
                    frmrep1.Show();
                    //FrmRptView Report2 = new FrmRptView("Reports//SuppPoTrans3.rpt", ("({Tbl_POSupplierHd.PoNo} = '") + com + "')", "Bt", "", "", 0, "");
                    //Report2.Show();
                }

                if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Supplier GRN", "", "", ""))
                {
                    if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        LoadReport();
                    }
              }


                GenerateBarCode();
                print();
                DataTableClear();
                DtData7.Rows.Clear();
              
               
                PnlLot.Visible = false;
                PnlLot.SendToBack();
                GrdLot.Rows.Clear();
                GrdSupGrn.Rows.Clear();               
                SW.SWCntrlsClear(this);
                DtData1.Rows.Clear();
                GrpMain.BringToFront();
                SW.SetFunctionalrights("Stores", "Supplier GRN");
                CmbPoType.Enabled = true;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");                
                dt.Rows.Clear();
              //  FillGrid();
                TxtLocationCode.Focus();
               
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        public void GenerateBarCode()
        {
            DataTable dt = new DataTable();
            byte[] imgbyte = null;
            int Max = DtAllocate7.Rows.Count;
            if (Max > 0)
            {
                for (int i = 0; i < Max; i++)
                {
                    using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                    {

                        string BRCode = DtAllocate7.Rows[i]["BarCode"].ToString();
                        var rslt = SW.GenerateBarCode(500, 200, BRCode);
                        rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                        imgbyte = ms.ToArray();

                        dt = BL.SupGrn(BRCode, TxtGrnDate.Text, TxtGrnNo.Text, TxtAccYear.Text, TxtSupCode.Text, TxtSupName.Text,
                        TxtDcNo.Text, TxtDcDate.Text, TxtBillNo.Text, TxtBillDate.Text, SWOT_MFG.MdlAuto.StrUserName,
                        SW.SWDateNow(), "InsertBRCode", TxtLocationCode.Text, TxtLocationName.Text, CmbPoType.Text, DtAllocate1, 
                        DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, txtSecurityNo.Text, txtSecurityDt.Text, TxtGRNValue.Text,
                        DtAllocate7, imgbyte, DtAllocateTool, TxtEwabillNo.Text, TxtWayBillDate.Text);
                       // dt = BL.BRgeneration("InsertBRCode", BRCode, imgbyte);
                    }
                }

            }
        }

        private void SetDBLogonForReport(ConnectionInfo connectionInfo, ReportDocument reportDocument)
        {
            Tables tables = reportDocument.Database.Tables;
            foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
            {
                TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                tableLogonInfo.ConnectionInfo = connectionInfo;
                table.ApplyLogOnInfo(tableLogonInfo);
            }
        }
        public void print()
        {
            
            string grn = TxtLocationCode.Text + TxtGrnNo.Text +"/"+ TxtAccYear.Text;
            DataTable DS = new DataTable();
            DS = BL.SupGrnSelect("GetBarCode", grn, "", "", "", "", "", "");
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    SW.Readinifile();
                    RptOut = new ReportDocument();
                    string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                    String reportPath = String.Format("{0}" + "Reports\\Bar1.rpt", PathNew);
                    //string reportPath = String.Format("{0}" + repPath, Path.GetDirectoryName(Application.StartupPath).Replace("bin", ""));
                    //string reportPath = String.Format("{0}" + "bin\\Debug\\Reports\\Bar1.rpt", PathNew);
                    RptOut.Load(reportPath);
                    ConnectionInfo connectionInfo = new ConnectionInfo();
                    connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                    connectionInfo.UserID = SW.ini_USERID.Trim();
                    connectionInfo.Password = SW.ini_PASSWORD.Trim();
                    SetDBLogonForReport(connectionInfo, RptOut);
                    // string strFormula = ("({Tbl_ItemMaster.ItemCode} = '") + DS.Tables[0].Rows[i]["ItemCode"].ToString() + "') and ({Tbl_ItemMaster.ItemName} = '" + DS.Tables[0].Rows[i]["ItemName"].ToString() + "')";
                    string data = DS.Rows[i]["BarCode"].ToString();


                    // string data = "GLO0031700005";
                    string strFormula = "({Tbl_SupGrnLot.BarCode} = '" + data.ToString() + "')";

                    //  string strFormula = "({Tbl_ItemMaster.ItemCode} = '" + txtItemcode.Text + "')";
                    //string strFormula = ("({Tbl_SupGrnLot.GrnNo} = ") + data.ToString() + ")";
                    //FrmRptView frmrep1 = new FrmRptView("Reports//Bar1.rpt", strFormula, "all", "", "", 0, "");
                    //  frmrep1.Show();
                    // int Copy = Convert.ToInt32(DS.Tables[0].Rows[i]["AcceptedQty"]);

                    // int ncopy = Convert.ToInt32(DtAllocate7.Rows[i]["LotQty"]);
                    //if (Copy > 1)
                    //{
                    //    ncopy = (Copy / 2) + 1;
                    //}
                    //else
                    //{
                    //    ncopy = 1;
                    //}

                    SetDBLogonForReport(connectionInfo, RptOut);
                    RptOut.RecordSelectionFormula = strFormula;
                    // for (int j = 0; j < ncopy; j++)
                    {
                        RptOut.PrintToPrinter(1, true, 0, 0);
                    }
                    RptOut.Close();
                    RptOut.Dispose();



                }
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
                        SW.SWComSearch("select distinct MfgPreFix,MfgCode,MfgName from Tbl_MFGLocation where MfgType='Vendor' and MfgCode='"+ TxtSupCode.Text+"' ", "BatchLocation", "MfgPreFix", "MfgCode", this, "where", "MFG Location", "Vendor Code", "ASC", "MfgName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":

                        if (CmbPoType.Text == "With PO")
                        {
                            SW.SWComSearch("select distinct a.SupCode,b.PartyName from ViwPoGrnPnd a, Tbl_VendorHd b  where a.SupCode=b.PartyCode and  a.LocationCode='"+ TxtLocationCode.Text +"' ", "Supplier", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd ", "Supplier", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    
                    case "PO":

                       // SW.SWComSearch("select a.PoNo,a.PoDate,a.ItemCode,b.ItemName,a.PndQty,b.Uom  from ViwPoGrnPnd  a,ViwItemDetails b where  a.ItemCode=b.ItemCode and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupCode=  '" + Convert.ToString(TxtSupCode.Text) + "'", "PO", "a.PoNo", "a.PoDate", this, "where", "Order No", "Order Date", "Desc", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "a.PndQty", "Pending Qty", "b.uom", "Uom", "", "", "", 0, "");
                       SW.SWComSearch("select a.PoNo,a.PoDate,a.ItemCode,b.ItemName,a.PndQty,b.Uom,c.CustomerPartNo  from ViwPoGrnPnd  a inner join ViwItemDetails b   on  a.ItemCode=b.ItemCode left join Tbl_ItemHd c on a.ItemCode=c.itemCode   where  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupCode=  '" + Convert.ToString(TxtSupCode.Text) + "'  and b.PoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "PO", "a.PoNo", "a.PoDate", this, "where", "Order No", "Order Date", "Desc", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "a.PndQty", "Pending Qty", "b.uom", "Uom", "c.CustomerPartNo", "CustomerPartNo", "", 0, "");
                     //   SW.SWComSearch("select a.PoNo,a.PoDate,a.ItemCode,b.ItemName,a.InwardQty,b.Uom,b.CustomerPartNo from Tbl_SupGateInward a,ViwItemDetails b,Tbl_Gateinward c where a.ItemCode=b.ItemCode and a.InwardNo=c.InwardNo  and  c.LocationCode='" + TxtLocationCode.Text + "' and  c.VendorCode=  '" + Convert.ToString(TxtSupCode.Text) + "'  and b.PoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "PO", "a.PoNo", "a.PoDate", this, "where", "Order No", "Order Date", "Desc", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "a.InwardQty", "Pending Qty", "b.uom", "Uom", "c.CustomerPartNo", "CustomerPartNo", "", 0, "");
                       break;


                    case "GateInward":
                        if (CmbPoType.Text == "Sales Return")
                        {
                            SW.SWComSearch("select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where a.VendorType in('Customer') and a.LocationCode='" + TxtLocationCode.Text + "' and  a.AccYear='" +MdlAuto.StrAccYearNew +"'", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
                        }

                        if (CmbPoType.Text == "WithOut PO")
                        {
                            String MM = " Select Distinct * from( select a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate from ViwPndGateInward a where a.VendorType='Petty Cash' and a.LocationCode='" + TxtLocationCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "') as a where 1=1";
                            SW.SWComSearch(MM, "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");


                        }
                        else
                        {
                            String MM = "Select Distinct * from (select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where  (a.VendorType='Supplier' or a.VType='Supplier') and a.LocationCode='" + TxtLocationCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' union all select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where  a.VendorType in('Both') and Vtype in('Supplier') and a.LocationCode='" + TxtLocationCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "') as a where 1=1";
                            SW.SWComSearch(MM, "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");

                            // SW.SWComSearch("select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where a.VendorType in('Supplier','Both') and (VType= 'Supplier' or VType is null) and a.LocationCode='" + TxtLocationCode.Text + "' and  a.AccYear='" + MdlAuto.StrAccYearNew + "'", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
                        }
                        break;

                    
                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        if (CmbPoType.Text == "With PO")
                        {
                          //  SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.PndQty,a.Uom from Tbl_ItemHd a,ViwPoGrnPnd b where a.ItemCode=b.ItemCode  and b.SupCode='"+ TxtSupCode.Text+"' and b.LocationCode='"+ TxtLocationCode.Text+"' ", "Item1", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.PndQty", "Pending Qty", "a.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                          // -sharmi-- string sql = "select a.ItemCode,b.ItemName,a.InwardQty,b.Uom,b.CustomerPartNo from Tbl_SupGateInward a,ViwItemDetails b,Tbl_Gateinward c where a.ItemCode=b.ItemCode and a.InwardNo=c.InwardNo  and  c.LocationCode='" + TxtLocationCode.Text + "' and  c.VendorCode=  '" + Convert.ToString(TxtSupCode.Text) + "' and  a.InwardNo=  '" + txtSecurityNo.Text + "'";

                            if (GateinwardApplicable == "NO")
                            {
                                string sql = "select * from (select a.ItemCode,a.ItemName,sum(b.PndQty) as PndQty ,a.Uom,A.CustomerPartNo from ViwItemDetails a,ViwPoGrnPnd b where a.ItemCode=b.ItemCode  and b.PndQty>0  and b.SupCode='" + TxtSupCode.Text + "' and b.LocationCode='" + TxtLocationCode.Text + "' and b.PoDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103) group by a.ItemCode,a.ItemName,a.Uom,A.CustomerPartNo) as a where 1=1";
                                SW.SWComSearch(sql, "Item1", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.PndQty", "pending Qty", "A.Uom", "Uom", "A.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");

                            }
                            else
                            {
                                string sql = "select Distinct a.ItemCode,b.ItemName,case when Type='Conversion' then d.ConversionQty*a.InwardQty else a.InwardQty end InwardQty,b.Uom,b.CustomerPartNo from Tbl_SupGateInward a inner join ViwItemDetails b on a.ItemCode=b.ItemCode inner join Tbl_Gateinward c on  a.InwardNo=c.InwardNo left Join Tbl_SupMat d on a.Itemcode=d.ItemCode and c.VendorCode= d.SupplierCode and b.ItemCode=d.ItemCode and d.RevNo in (select MAX(RevNo) from Tbl_SupMat  where SupplierCode=d.SupplierCode and itemcode=d.ItemCode) where c.LocationCode='" + TxtLocationCode.Text + "' and  c.VendorCode=  '" + Convert.ToString(TxtSupCode.Text) + "' and  a.InwardNo=  '" + txtSecurityNo.Text + "'";
                                //"select * from (select a.ItemCode,a.ItemName,sum(b.PndQty) as PndQty ,a.Uom,c.CustomerPartNo from ViwItemDetails a,ViwPoGrnPnd b,Tbl_ItemHd c   where a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.itemCode  and b.SupCode='" + TxtSupCode.Text + "' and b.LocationCode='" + TxtLocationCode.Text + "' InwardNo by a.ItemCode,a.ItemName,a.Uom,c.CustomerPartNo) as a";
                                // string sql = "select * from (select a.ItemCode,a.ItemName,sum(b.PndQty) as PndQty ,a.Uom from ViwItemDetails a,ViwPoGrnPnd b where a.ItemCode=b.ItemCode  and b.PndQty>0  and b.SupCode='" + TxtSupCode.Text + "' and b.LocationCode='" + TxtLocationCode.Text + "' and b.PoDate<=convert(datetime,'"+MdlAuto.StrAccFinalDate+"',103) group by a.ItemCode,a.ItemName,a.Uom) as a";
                                //string sql = "select Distinct a.ItemCode,b.ItemName,case when Type='Conversion' then d.ConversionQty*a.InwardQty else a.InwardQty end InwardQty,b.Uom,b.CustomerPartNo from Tbl_SupGateInward a inner join ViwItemDetails b on a.ItemCode=b.ItemCode inner join Tbl_Gateinward c on  a.InwardNo=c.InwardNo left Join Tbl_SupMat d on a.Itemcode=d.ItemCode and c.VendorCode= d.SupplierCode and b.ItemCode=d.ItemCode and d.RevNo in (select MAX(RevNo) from Tbl_SupMat  where SupplierCode=d.SupplierCode and itemcode=d.ItemCode) where c.LocationCode='" + TxtLocationCode.Text + "' and  c.VendorCode=  '" + Convert.ToString(TxtSupCode.Text) + "'";
                                SW.SWComSearch(sql, "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.InwardQty", "Inward Qty", "b.Uom", "Uom", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");

                            }
                        }
                        else if (CmbPoType.Text == "Sales Return")
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName,Uom,CustomerPartNo from Tbl_ItemHd where Approval=1 and   MainGroup in ('FG','CM','SF','PK','CO')", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "Uom", "Uom", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            if (MdlAuto.Gateinward == 1)
                            {

                                string sql = "select Distinct a.ItemCode,b.ItemName, a.InwardQty ,b.Uom,b.CustomerPartNo from Tbl_CustGateInward a,ViwItemDetails b,Tbl_Gateinward c where a.ItemCode=b.ItemCode and a.InwardNo=c.InwardNo  and  c.LocationCode='" + TxtLocationCode.Text + "' and  c.VendorCode=  '" + Convert.ToString(TxtSupCode.Text) + "' and  a.InwardNo=  '" + txtSecurityNo.Text + "'";

                                SW.SWComSearch(sql, "Item1", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.InwardQty", "Inward Qty", "b.Uom", "Uom", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select distinct ItemCode,ItemName,Uom,CustomerPartNo from Tbl_ItemHd where Approval=1", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "Uom", "Uom", "CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            }
                        }
                        break;

                    case  "GoodsReceiptNote(Supplier)":
                        string str1 = "select distinct a.GrnNo,a.GrnDate,a.SupplierCode from Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemHd c where a.GrnNo=b.GrnNo and b.ItemCode=c.ItemCode  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.GrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtsLocationName.Text != "Press F1 For Choose")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtslocationCode.Text + "'";
                        }
                        if (TxtsSuppName.Text != "Press F1 For Choose")
                        {
                            str1 = str1 + "and" + " " + "a.SupplierCode=" + "'" + TxtsSuppCode.Text + "'";
                        }

                        if (TxtsItemName.Text != "Press F1 For Choose")
                        {
                            str1 = str1 + "and" + " " + "b.ItemCode=" + "'" + TxtsItemCode.Text + "'";
                        }

                        SW.SWComSearch(str1, "GoodsReceiptNote(Supplier)", " a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "a.SupplierCode", "Supplier Code", "", "", "", "", "", "", "", "", "", 0, "");


                        break;

                    case "EditSupplier(Supplier)":
                        string str2 = "select distinct a.SupplierCode,a.SupplierName from Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemHd c where a.GrnNo=b.GrnNo and b.ItemCode=c.ItemCode  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.GrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtsLocationName.Text != "Press F1 For Choose")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtslocationCode.Text + "'";
                        }
                        if (TxtSGrnNo.Text != "Press F1 For Choose")
                        {
                            str2 = str2 + "and" + " " + "a.GrnNo=" + "'" + TxtSGrnNo.Text + "'";
                        }

                        if (TxtsItemName.Text != "Press F1 For Choose")
                        {
                            str2 = str2 + "and" + " " + "b.ItemCode=" + "'" + TxtsItemCode.Text + "'";
                        }

                        SW.SWComSearch(str2, "EditSupplier(Supplier)", " a.SupplierCode", "a.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");


                        break;

                    case "EditLocation(Supplier)":
                        string str3 = "select distinct a.LocationCode,d.LocationName from Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemHd c,tbl_Location d where a.GrnNo=b.GrnNo and b.ItemCode=c.ItemCode and a.locationCode=d.locationCode  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.GrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtsSuppName.Text != "Press F1 For Choose")
                        {
                            str3 = str3 + "and" + " " + "a.SupplierCode=" + "'" + TxtsSuppCode.Text + "'";
                        }
                        if (TxtSGrnNo.Text != "Press F1 For Choose")
                        {
                            str3 = str3 + "and" + " " + "a.GrnNo=" + "'" + TxtSGrnNo.Text + "'";
                        }

                        if (TxtsItemName.Text != "Press F1 For Choose")
                        {
                            str3 = str3 + "and" + " " + "b.ItemCode=" + "'" + TxtsItemCode.Text + "'";
                        }

                        SW.SWComSearch(str3, "EditLocation(Supplier)", " a.LocationCode", "d.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EditItem(Supplier)":
                        string str4 = "select distinct b.itemCode,c.itemName,c.CustomerPartNo from Tbl_SupGrnHd A,Tbl_SupGrnDt B,tbl_itemHd c,tbl_Location d where a.GrnNo=b.GrnNo and b.ItemCode=c.ItemCode and a.locationCode=d.locationCode  and a.Accyear='" + MdlAuto.StrAccYear + "' and a.GrnDate between '" + Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy") + "' and '" + Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy") + "'";


                        if (TxtsSuppName.Text != "Press F1 For Choose")
                        {
                            str4 = str4 + "and" + " " + "a.SupplierCode=" + "'" + TxtsSuppCode.Text + "'";
                        }
                        if (TxtSGrnNo.Text != "Press F1 For Choose")
                        {
                            str4 = str4 + "and" + " " + "a.GrnNo=" + "'" + TxtSGrnNo.Text + "'";
                        }

                        if (TxtsLocationName.Text != "Press F1 For Choose")
                        {
                            str4 = str4 + "and" + " " + "a.locationCode=" + "'" + TxtslocationCode.Text + "'";
                        }

                        SW.SWComSearch(str4, "EditItem(Supplier)", " b.itemCode", "c.itemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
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
                        int RowCount = GrdGrnSlMain.RowCount;
                        if ((GrdGrnSlMain.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GrdGrnSlMain.RowCount;
                            GrdGrnSlMain.Rows.Add();
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdGrnSlMain.Rows[RowCount - 1].Cells[1].Selected = true;
                            GrdGrnSlMain.CurrentCell = GrdGrnSlMain.Rows[RowCount - 1].Cells[1];
                        }
                        else
                        {
                            GrdGrnSlMain.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdGrnSlMain.CurrentRow.Cells[1].Selected = true;
                            GrdGrnSlMain.CurrentCell = GrdGrnSlMain.CurrentRow.Cells[1];
                        }
                        break;
              
                    
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                       
                        string LocCode, LocName;
                        LocCode = TxtLocationCode.Text;
                        LocName = TxtLocationName.Text;
                        //SW.SWCntrlsClear(this);
                        GrdSupGrn.Rows.Clear();
                        TxtLocationCode.Text = LocCode;
                        TxtLocationName.Text = LocName;
                        CodeGen();
                        TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                        break;
                    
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

                                        txtSecurityNo.Text = FrmView.listvar;
                                        txtSecurityDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                        TxtSupCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                                        TxtSupName.Text = FrmView.ListSubVar1;
                                        TxtDcNo.Text = FrmView.ListSubVar2;
                                        string a = SW.SWGet_Name("DCDate", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                                        if (a=="")
                                        {
                                            TxtDcDate.Text = "";
                                        }
                                        else
                                        {
                                            TxtDcDate.Text = Convert.ToDateTime(a).ToString("dd/MM/yyyy");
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
                                        TxtEwabillNo.Text = SW.SWGet_Name("EwayBillNo", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                                        String abc = SW.SWGet_Name("EwayBillDate", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                                        if (abc == "")
                                        {
                                            TxtWayBillDate.Text = "";
                                        }
                                        else
                                        {
                                            TxtWayBillDate.Text = Convert.ToDateTime(abc).ToString("dd/MM/yyyy");
                                        }
                       
                                        GrdSupGrn.Rows.Clear();
                                        DataTableClear();

                                        if (CmbPoType.Text == "With PO")
                                        {
                                            DataTable ds = new DataTable();
                                            ds = BL.SupGrnSelect("AutofillGateInward", TxtLocationCode.Text, TxtSupCode.Text, txtSecurityNo.Text, "", "", "", "");
                                            
                                            GrdSupGrn.Rows.Clear();
                                            if (ds.Rows.Count > 0)
                                            {
                                                for (int i = 0; i < ds.Rows.Count; i++)
                                                {
                                                    GrdSupGrn.Rows.Add();
                                                    GrdSupGrn.Rows[i].Cells[0].Value = ds.Rows[i]["ItemCode"].ToString();
                                                    GrdSupGrn.Rows[i].Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", ds.Rows[i]["ItemCode"].ToString()));
                                                    GrdSupGrn.Rows[i].Cells[2].Value = ds.Rows[i]["ItemName"].ToString();
                                                    GrdSupGrn.Rows[i].Cells[3].Value = ds.Rows[i]["InwardQty"].ToString();
                                                    GrdSupGrn.Rows[i].Cells[4].Value = ds.Rows[i]["InwardQty"].ToString();
                                                    GrdSupGrn.Rows[i].Cells[7].Value = ds.Rows[i]["Uom"].ToString();
                                                    GrdSupGrn.Rows[i].Cells[8].Value = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_SupMat", "ItemCode",ds.Rows[i]["ItemCode"].ToString()));
                                                    int expiryDays = Convert.ToInt16(SW.SWGet_Name("ExpiryDays", "Tbl_itemhd", "ItemCode", ds.Rows[i]["ItemCode"].ToString()));
                                                    if (expiryDays > 0)
                                                    {
                                                        GrdSupGrn.Columns[13].Visible = true;
                                                        // Assuming TxtGrnDate.Text is in a valid date format like "dd/MM/yyyy"
                                                        DateTime grnDate;
                                                        if (DateTime.TryParseExact(TxtGrnDate.Text, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out grnDate))
                                                        {
                                                            if (expiryDays != 0)
                                                            {
                                                                DateTime expiryDate = grnDate.AddDays(expiryDays - 1);
                                                                GrdSupGrn.Rows[i].Cells[13].Value = expiryDate.ToString("dd/MM/yyyy");
                                                            }
                                                        }
                                                        else
                                                        {
                                                            // Handle invalid date format
                                                            GrdSupGrn.Rows[i].Cells[13].Value = "Invalid Date Format";
                                                        }
                                                    }
                                                    else
                                                    {
                                                        GrdSupGrn.Columns[13].Visible = false;
                                                    }
                                                    //// Assuming TxtGrnDate.Text is in a valid date format like "dd/MM/yyyy"
                                                    //DateTime grnDate;
                                                    //if (DateTime.TryParseExact(TxtGrnDate.Text, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out grnDate))
                                                    //{
                                                    //    int expiryDays = Convert.ToInt16(SW.SWGet_Name("ExpiryDays", "Tbl_itemhd", "ItemCode", ds.Rows[i]["ItemCode"].ToString()));
                                                    //    if (expiryDays != 0)
                                                    //    {
                                                    //        DateTime expiryDate = grnDate.AddDays(expiryDays - 1);
                                                    //        TxtExpiryDays.Text = expiryDate.ToString("dd/MM/yyyy");
                                                    //    }
                                                    //}
                                                    //else
                                                    //{
                                                    //    // Handle invalid date format
                                                    //    TxtExpiryDays.Text = "Invalid Date Format";
                                                    //}


                                                }
                                            }
                                        }

                                        else
                                        {
                                            if (MdlAuto.Gateinward == 1)
                                            {

                                                DataTable DS = new DataTable();
                                                DS = BL.SupGrnSelect("AutofillGateInwardFill", TxtLocationCode.Text, TxtSupCode.Text, txtSecurityNo.Text, "", "", "", "");
                                                GrdSupGrn.Rows.Clear();
                                                if (DS.Rows.Count > 0)
                                                {
                                                    for (int i = 0; i < DS.Rows.Count; i++)
                                                    {
                                                        GrdSupGrn.Rows.Add();
                                                        GrdSupGrn.Rows[i].Cells[0].Value = DS.Rows[i]["ItemCode"].ToString();
                                                        GrdSupGrn.Rows[i].Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        GrdSupGrn.Rows[i].Cells[2].Value = DS.Rows[i]["ItemName"].ToString();
                                                        GrdSupGrn.Rows[i].Cells[3].Value = DS.Rows[i]["InwardQty"].ToString();
                                                        GrdSupGrn.Rows[i].Cells[4].Value = DS.Rows[i]["InwardQty"].ToString();
                                                        GrdSupGrn.Rows[i].Cells[7].Value = DS.Rows[i]["Uom"].ToString();
                                                        GrdSupGrn.Rows[i].Cells[8].Value = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_SupMat", "ItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        int expiryDays = Convert.ToInt16(SW.SWGet_Name("ExpiryDays", "Tbl_itemhd", "ItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        if (expiryDays > 0)
                                                        {
                                                            GrdSupGrn.Columns[13].Visible = true;
                                                            // Assuming TxtGrnDate.Text is in a valid date format like "dd/MM/yyyy"
                                                            DateTime grnDate;
                                                            if (DateTime.TryParseExact(TxtGrnDate.Text, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out grnDate))
                                                            {
                                                                if (expiryDays != 0)
                                                                {
                                                                    DateTime expiryDate = grnDate.AddDays(expiryDays - 1);
                                                                    GrdSupGrn.Rows[i].Cells[13].Value = expiryDate.ToString("dd/MM/yyyy");
                                                                }
                                                            }
                                                            else
                                                            {
                                                                // Handle invalid date format
                                                                GrdSupGrn.Rows[i].Cells[13].Value = "Invalid Date Format";
                                                            }
                                                        }
                                                        else
                                                        {
                                                            GrdSupGrn.Columns[13].Visible = false;
                                                        }
                                                        //// Assuming TxtGrnDate.Text is in a valid date format like "dd/MM/yyyy"
                                                        //DateTime grnDate;
                                                        //if (DateTime.TryParseExact(TxtGrnDate.Text, "dd/MM/yyyy", null, System.Globalization.DateTimeStyles.None, out grnDate))
                                                        //{
                                                        //    int expiryDays = Convert.ToInt16(SW.SWGet_Name("ExpiryDays", "Tbl_itemhd", "ItemCode", DS.Rows[i]["ItemCode"].ToString()));
                                                        //    if (expiryDays != 0)
                                                        //    {
                                                        //        DateTime expiryDate = grnDate.AddDays(expiryDays - 1);
                                                        //        TxtExpiryDays.Text = expiryDate.ToString("dd/MM/yyyy");
                                                        //    }
                                                        //}
                                                        //else
                                                        //{
                                                        //    // Handle invalid date format
                                                        //    TxtExpiryDays.Text = "Invalid Date Format";
                                                        //}

                                                    }
                                                }
                                            }
                                        }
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
                            //    TxtSupCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                            //    TxtSupName.Text = FrmView.ListSubVar1;
                            //    TxtDcNo.Text = FrmView.ListSubVar2;
                            //    if (FrmView.ListSubVar3 == "")
                            //    {
                            //        TxtDcDate.Text = "";
                            //    }
                            //    else
                            //    {
                            //        TxtDcDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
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

                            //    GrdSupGrn.Rows.Clear();
                            //    DataTableClear();
                            //}
                        
                        
                        break;

                    case "Supplier":
                        TxtSupCode.Text = FrmView.listvar;
                        TxtSupName.Text = FrmView.ListSubVar;
                        GrdSupGrn.Rows.Clear();
                        DataTableClear();
                        break;

                    case "Item":
                        RowCount = GrdSupGrn.RowCount;
                        if ((GrdSupGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {

                            if (SW.SWGridCheckReapted(GrdSupGrn, FrmView.listvar, 0))
                            {
                                //if (CmbPoType.Text == "WithOut PO")
                                //{
                                //    string PoNo = SW.SWGet_NameThree("PoNo", "ViwPoGrnPnd", "LocationCode", TxtLocationCode.Text, "SupCode", TxtSupCode.Text, "ItemCode", FrmView.listvar);
                                //    if (Convert.ToString(PoNo) != "")
                                //    {
                                //        MessageBox.Show("This Item Code has Purchase Order: " + PoNo, SW.strCompanyName);
                                //        return;
                                //    }
                                //}
                                RowCount = GrdSupGrn.RowCount;                          
                                GrdSupGrn.Rows.Add();
                                GrdSupGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar1;
                                GrdSupGrn.Rows[RowCount - 1].Cells[8].Value = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_SupMat", "ItemCode", FrmView.listvar));
                                GrdSupGrn.Rows[RowCount - 1].Cells[4].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSupGrn, FrmView.listvar,0))
                            {
                                //if (CmbPoType.Text == "WithOut PO")
                                //{
                                //    string PoNo = SW.SWGet_NameThree("PoNo", "ViwPoGrnPnd", "LocationCode", TxtLocationCode.Text, "SupCode", TxtSupCode.Text, "ItemCode", FrmView.listvar);
                                //    if (Convert.ToString(PoNo) != "")
                                //    {
                                //        MessageBox.Show("This Item Code has Purchase Order: " + PoNo, SW.strCompanyName);
                                //        return;
                                //    }
                                //}                               
                                GrdSupGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdSupGrn.CurrentRow.Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_itemhd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdSupGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                                GrdSupGrn.CurrentRow.Cells[8].Value = Convert.ToString(SW.SWGet_Name("Purchaseuom", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.CurrentRow.Cells[4].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "Item1":
                        RowCount = GrdSupGrn.RowCount;
                        if ((GrdSupGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdSupGrn, FrmView.listvar, 0))
                            {
                                RowCount = GrdSupGrn.RowCount;
                                GrdSupGrn.Rows.Add();
                                GrdSupGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                string UOM = Convert.ToString(FrmView.ListSubVar2);
                                string PurchaseUOM = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                //if (UOM == PurchaseUOM)
                                //{
                                //    GrdSupGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                //}
                                //else
                                //{
                                //    GrdSupGrn.Rows[RowCount - 1].Cells[4].Value = "0.00";
                                //}
                                GrdSupGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GrdSupGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar2;
                                GrdSupGrn.Rows[RowCount - 1].Cells[8].Value = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.Rows[RowCount - 1].Cells[4].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.Rows[RowCount - 1].Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSupGrn, FrmView.listvar, 0))
                            {
                                GrdSupGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdSupGrn.CurrentRow.Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdSupGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                string UOM = Convert.ToString(FrmView.ListSubVar2);
                                string PurchaseUOM = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                //if (UOM == PurchaseUOM)
                                //{
                                //    GrdSupGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                //}
                                //else
                                //{
                                //    GrdSupGrn.CurrentRow.Cells[4].Value = "0.00";
                                //}
                                GrdSupGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GrdSupGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar2;
                                GrdSupGrn.CurrentRow.Cells[8].Value = Convert.ToString(SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.CurrentRow.Cells[4].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.CurrentRow.Cells[4];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        break;



                    case "PO":
                        RowCount = GrdSupGrn.RowCount;
                        if ((GrdSupGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSupGrn, FrmView.listvar,FrmView.ListSubVar1,3,9))
                            {
                                RowCount = GrdSupGrn.RowCount;
                                GrdSupGrn.Rows.Add();
                                
                                GrdSupGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.listvar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[4].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdSupGrn.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar1;
                                GrdSupGrn.Rows[RowCount - 1].Cells[10].Value = FrmView.ListSubVar2;
                                GrdSupGrn.Rows[RowCount - 1].Cells[11].Value = SW.SWGetTblFld("OrdQty", "Tbl_POSupplierDt", "PoNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar1, "", "");
                              
                                GrdSupGrn.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar3;
                                GrdSupGrn.Rows[RowCount - 1].Cells[18].Value = FrmView.ListSubVar4;
                                GrdSupGrn.Rows[RowCount - 1].Cells[14].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.Rows[RowCount - 1].Cells[14];

                            }
                            else
                            {
                                MessageBox.Show("This Order No  and Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSupGrn, FrmView.listvar,9))
                            {
                                GrdSupGrn.CurrentRow.Cells[3].Value = FrmView.listvar;
                               // GrdSupGrn.CurrentRow.Cells[1].Value = Convert.ToString(SW.SWGet_Name("CustomerPartNo", "Tbl_ItemHd", "ItemCode", FrmView.listvar));
                                GrdSupGrn.CurrentRow.Cells[4].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdSupGrn.CurrentRow.Cells[9].Value = FrmView.ListSubVar1;
                                GrdSupGrn.CurrentRow.Cells[10].Value = FrmView.ListSubVar2;
                                GrdSupGrn.CurrentRow.Cells[12].Value = FrmView.ListSubVar3;
                                GrdSupGrn.CurrentRow.Cells[18].Value = FrmView.ListSubVar4;

                                GrdSupGrn.CurrentRow.Cells[14].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.CurrentRow.Cells[14];
                            }
                            else
                            {
                                MessageBox.Show("This Order No  and Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                    
                        break;
                    case "GoodsReceiptNote(Supplier)":
                        TxtSGrnNo.Text = FrmView.listvar;
                        TxtSGrnNo.ForeColor = Color.Black;
                        break;
                    case "EditLocation(Supplier)":
                        TxtslocationCode.Text = FrmView.listvar;
                        TxtsLocationName.Text = FrmView.ListSubVar;
                        TxtsLocationName.ForeColor=Color.Black;
                        break;
                    case "EditSupplier(Supplier)":
                        TxtsSuppCode.Text = FrmView.listvar;
                        TxtsSuppName.Text = FrmView.ListSubVar;
                        TxtsSuppName.ForeColor = Color.Black;
                        break;
                    case "EditItem(Supplier)":
                        TxtsItemCode.Text = FrmView.listvar;
                        TxtsItemName.Text = FrmView.ListSubVar;
                        TxtsItemName.ForeColor = Color.Black;
                        break;
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String GoodsReceiptNo)
        {
            try
            {
               DataTable DS = new DataTable();
                DS = BL.SupGrnSelect("SelectHd", GoodsReceiptNo,"","","","","","");
                if (DS.Rows.Count > 0)
                {
                    string[] no = GoodsReceiptNo.Split('/');

                    TxtGrnNo.Text = no[0].Substring(no[0].Length - 5, 5);

                    if (Convert.ToString(DS.Rows[0]["GrnDate"]) == "")
                    {
                        TxtGrnDate.Text = "";
                    }
                    else
                    {
                        TxtGrnDate.Text = Convert.ToDateTime(DS.Rows[0]["GrnDate"]).ToString("dd/MM/yyyy");
                    }
                    
                    TxtAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                    TxtSupCode.Text = DS.Rows[0]["SupplierCode"].ToString();
                    TxtSupName.Text = DS.Rows[0]["SupplierName"].ToString();


                    txtSecurityNo.Text = DS.Rows[0]["SecurityNo"].ToString();
                    if (Convert.ToString(DS.Rows[0]["SecurityDate"]) == "")
                    {
                        txtSecurityDt.Text = "";
                    }
                    else
                    {
                        txtSecurityDt.Text = Convert.ToDateTime(DS.Rows[0]["SecurityDate"]).ToString("dd/MM/yyyy");
                    }

                    TxtDcNo.Text = DS.Rows[0]["DCNo"].ToString();
                    if (Convert.ToString(DS.Rows[0]["DCDate"]) == "")
                    {
                        TxtDcDate.Text = "";
                    }
                    else
                    {
                        TxtDcDate.Text = Convert.ToDateTime(DS.Rows[0]["DCDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtBillNo.Text = DS.Rows[0]["BillNo"].ToString();
                    TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = DS.Rows[0]["LocationName"].ToString();
                    CmbPoType.Text = DS.Rows[0]["PoType"].ToString();
                     if (Convert.ToString(DS.Rows[0]["BillDate"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = Convert.ToDateTime(DS.Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
                    }
                
                    string Time = Convert.ToDateTime(DS.Rows[0]["EntryDate"].ToString()).ToString("hh:mm tt");
                    if (Time == "12:00 AM")
                    {
                        TxtGRNTime.Text = "";
                    }
                    else
                    {
                        TxtGRNTime.Text = Time;
                    }
                    TxtGRNValue.Text = DS.Rows[0]["GrnValue"].ToString();
                    TxtEwabillNo.Text = DS.Rows[0]["EwayBillNo"].ToString();
                    if (Convert.ToString(DS.Rows[0]["EwayBillDate"]) == "")
                    {
                        TxtWayBillDate.Text = "";
                    }
                    else
                    {
                        TxtWayBillDate.Text = Convert.ToDateTime(DS.Rows[0]["EwayBillDate"]).ToString("dd/MM/yyyy");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void DisplayDtTable(String GoodsReceiptNo)
        {
            try
            {
                GrdSupGrn.Rows.Clear();
                DataTable DS = new DataTable();
                DS = BL.SupGrnSelect("SelectDt", GoodsReceiptNo,"","","","","",""); 
                int row = DS.Rows.Count;
                if (row>0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSupGrn.Rows.Add();
                        GrdSupGrn.Rows[i].Cells[0].Value = DS.Rows[i]["ItemCode"].ToString();
                        GrdSupGrn.Rows[i].Cells[1].Value = SW.SWGetTblFld("CustomerPartNo", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdSupGrn.Rows[i].Cells[2].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdSupGrn.Rows[i].Cells[3].Value = DS.Rows[i]["PndQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[4].Value = DS.Rows[i]["DcQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[5].Value = DS.Rows[i]["ReceivedQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[6].Value = DS.Rows[i]["ShortageQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[7].Value = DS.Rows[i]["Uom"].ToString();
                        GrdSupGrn.Rows[i].Cells[8].Value = DS.Rows[i]["PurchaseUOM"].ToString();
                        GrdSupGrn.Rows[i].Cells[9].Value = DS.Rows[i]["ConversionQty"].ToString();
                        GrdSupGrn.Rows[i].Cells[11].Value = Convert.ToString(DS.Rows[i]["Rate"]);
                        GrdSupGrn.Rows[i].Cells[12].Value = Convert.ToString(DS.Rows[i]["Value"]);
                       // GrdSupGrn.Rows[i].Cells[13].Value = Convert.ToDateTime(DS.Rows[i]["ExpiryDate"]).ToString("dd/MM/yyyy");
                        GrdSupGrn.Rows[i].Cells[14].Value = DS.Rows[i]["Remarks"].ToString();
                        //if (Convert.ToString(DS.Rows[i]["LotNo"]).ToString() == "1")
                        //{
                        //    GrdSupGrn.Rows[i].Cells[10].Value = true;
                        //}
                        //else
                        //{
                        //    GrdSupGrn.Rows[i].Cells[10].Value = false;
                        //}
                        SW.SWRowHeaderNo(GrdSupGrn);
                    }
                }
                CalculateTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPacking(String Type,string GrnNo)
        {
            try
            {
                DtData5 = BL.SupGrnSelect1("SelectPacking", GrnNo, "", "","","","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }

        public void DisplayLot(String Type, string GrnNo)
        {
            try
            {
                DtData7 = BL.SupGrnSelect1("SelectLot", GrnNo, "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        public void DisplayTool(String Type, string GrnNo)
        {
            try
            {
                DtDataTool = BL.SupGrnSelect1("SelectTool", GrnNo, "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }


        public void DisplaySerialNoMain(String Type, string GrnNo)
        {
            try
            {
                DtData3 = BL.SupGrnSelect1("SerialNoMain", GrnNo, "", "","","","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplaySerialNo(String Type,string GrnNo)
        {
            try
            {
                DtData4 = BL.SupGrnSelect1("SerialNo", GrnNo, "", "","","","","","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplaySchedule(String Type, string GrnNo)
        {
            try
            {
                DtData2 = BL.SupGrnSelect1("SelectPO", GrnNo, "", "","","","","","");
                double sum = 0.00;
                for (int i = 0; i < DtData2.Rows.Count; i++)
                {
                    if (Convert.ToString(DtData2.Rows[i]["Amount"]) != "")
                    {
                        sum += Convert.ToDouble(DtData2.Rows[i]["Amount"]);
                    }
                }
                TxtGRNValue.Text = sum.ToString("0.00");   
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
                SW.SetFunctionalrights("Stores", "Supplier GRN");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DtData6.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TransactionNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("TransactionDate", typeof(string)));
                DtData6.Columns.Add(new DataColumn("CustomerCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Flag", typeof(int)));
                DtData6.Columns.Add(new DataColumn("EntryDate", typeof(DateTime)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int))); 

              
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                
                SW.SWGridColor(GrdSupGrn);
                SW.SWRowHeaderNo(GrdSupGrn);

                SW.SWGridColor(GrdGrnSlMain);
                SW.SWRowHeaderNo(GrdGrnSlMain);

                SW.SWGridColor(GrdInnGRN);
                SW.SWRowHeaderNo(GrdInnGRN);


                SW.SWGridColor(GridSchedule);
                SW.SWRowHeaderNo(GridSchedule);

                SW.SWGridColor(GrdLot);
                SW.SWRowHeaderNo(GrdLot);

                GrdSupGrn.Enabled = true;
                DTP1.Value = DateTime.Now;
                SW.SWFormButtonStatus(this, "");
                
                TxtGrnNo.ReadOnly = true;
               
              //  FillGrid();

                TxtLocationCode.Focus();
                GrdInnGRN.Rows.Clear();
                GrdGrnSerial.Rows.Clear();
                TxtTot.Text = "0.00";
                CmbPoType.Text = "With PO";
                //GrdSupGrn.Columns[3].ReadOnly = true;
                TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");

             
                GateinwardApplicable = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "GateInwardApplicable", "NO");

                if (GateinwardApplicable == "NO")
                {
                    txtSecurityNo.Enabled = false;
                    txtSecurityDt.Enabled = false;
                    TxtSupCode.Enabled = true;
                }


                DtData1.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PndQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("DcQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("ShortageQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("PurchaseUOM", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ConversionQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Rate", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Value", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ExpiryDate", typeof(String)));
                //DtData1.Columns.Add(new DataColumn("LotNo", typeof(int)));
                


                DtData2.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PoNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("PoDate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SchlNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SchDate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("Rate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("PndQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SchQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("AdvisedQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ConversionWgt", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ConversionQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("Amount", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PoSelect", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));

               
                DtData3.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BatchPreFix", typeof(string)));
                DtData3.Columns.Add(new DataColumn("StartingNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("EndingNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData3.Columns.Add(new DataColumn("RowNo", typeof(int)));


                DtData4.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("LocationCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BatchNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BatchQty", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SerialNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("BSlNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData4.Columns.Add(new DataColumn("PoNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));


                DtData5.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("NOC", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PPCQty", typeof(string)));
                DtData5.Columns.Add(new DataColumn("TotalQty", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData5.Columns.Add(new DataColumn("RowNo", typeof(int)));



                DtData7.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("LotQty", typeof(double)));
                DtData7.Columns.Add(new DataColumn("LotNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("BarCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));

                DtDataTool.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtDataTool.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtDataTool.Columns.Add(new DataColumn("Qty", typeof(String)));
                DtDataTool.Columns.Add(new DataColumn("SampleItem", typeof(String)));
               // DtData7.Columns.Add(new DataColumn("BarCode", typeof(String)));
                DtDataTool.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtDataTool.Columns.Add(new DataColumn("RowNo", typeof(int)));
                //DtDataTool.Columns.Add(new DataColumn("ItemCode", typeof(string)));
               
               

                CodeGen();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                LotSerialNoGeneration();
                String Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
                if (Gateinward == "No")
                {
                    MdlAuto.Gateinward = 0;
                }
                else
                {
                    MdlAuto.Gateinward = 1;
                }
                if (Gateinward == "Yes")
                {
                    CmbPoType.Enabled = true;
                    txtSecurityNo.Enabled = true;
                    TxtSupCode.ReadOnly = true;
                    TxtSupCode.Enabled = false;
                    txtSecurityNo.Tag = " S Gate InwardNo";
                    txtSecurityDt.Tag = "D Gate InwardDate";
                    GrdSupGrn.Columns[10].Visible = false;
                    GrdSupGrn.Columns[11].Visible = false;
                    GrdSupGrn.Tag = "SOSOOOOOOOOOOO";
                    
                }
                else if (Gateinward == "No")
                {
                    txtSecurityDt.Tag = "";
                    txtSecurityNo.Tag = "";
                    CmbPoType.Text = "WithOut PO";
                    CmbPoType.Enabled = false;
                    txtSecurityNo.Enabled = false;
                    TxtSupCode.ReadOnly = false;
                    GrdSupGrn.Columns[10].Visible = true;
                    GrdSupGrn.Columns[11].Visible = true;
                    TxtSupCode.Enabled = true;
                    GrdSupGrn.Tag = "SOSOOOOOOOONNO";

                }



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
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {
                    PreFix = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                    if (Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value)!="")
                    {
                        if (Convert.ToInt16(PreFix.Length) != 7)
                        {
                            MessageBox.Show("Batch Prefix Should Be Must 6 Digit", SW.strCompanyName);
                            GrdGrnSlMain.Rows[i].Cells[1].Value = "";
                            return;
                        }
                    }
                    StartNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[3].Value);
                    EndNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[4].Value);
                    RangeCount = (Convert.ToDouble(EndNo) - Convert.ToDouble(StartNo)) + 1;
                    TotalCount = TotalCount + RangeCount;
                }

                TxtSerialNoTotal.Text = TotalCount.ToString();


                if (TxtSerialNoTotal.Text == "")
                {
                    TxtSerialNoTotal.Text = "0.0";
                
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
            DS = BL.SupGrnSelect("Fill",SWOT_MFG.MdlAuto.StrAccYear,"","","","","","");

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

        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataTable DS = new DataTable();
            DS = BL.SupGrnSelect("FillShow", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "");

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


            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i < row; i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
            //    }
            //}
        }

        private void FillPackingGrid(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdInnGRN.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim())  & (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            {
                                GrdInnGRN.Rows.Add();
                                GrdInnGRN.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["NOC"].ToString();
                                GrdInnGRN.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["PPCQty"].ToString();
                                GrdInnGRN.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["TotalQty"].ToString();
                                intr += 1;
                            }
                        }
                        
                        double dblTotal = 0, TotQty = 0;
                        for (int i = 0; i < GrdInnGRN.Rows.Count; i++)
                        {
                            dblTotal = (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[0].Value)) * (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[1].Value));
                            GrdInnGRN.Rows[i].Cells[2].Value = dblTotal;
                            TotQty = TotQty + dblTotal;
                             
                        }
                        TxtTot.Text = TotQty.ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillSerialNoGrid(DataTable DataTab1, string st)
        {
            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab1.ToString();
                    
                    if (st == "DtData4")
                    {
                        GrdGrnSerial.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab1.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["GrnNo"].ToString() ==TxtLocationCode.Text+""+ TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()) &&  (DtData4.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            {
                                GrdGrnSerial.Rows.Add();
                                GrdGrnSerial.Rows[intr].Cells[0].Value = DataTab1.Rows[inti]["ItemCode"].ToString();
                                GrdGrnSerial.Rows[intr].Cells[1].Value = DataTab1.Rows[inti]["BatchNo"].ToString();
                                GrdGrnSerial.Rows[intr].Cells[2].Value = DataTab1.Rows[inti]["BatchQty"].ToString();
                                GrdGrnSerial.Rows[intr].Cells[3].Value = DataTab1.Rows[inti]["SerialNo"].ToString();
                                GrdGrnSerial.Rows[intr].Cells[4].Value = DataTab1.Rows[inti]["BSlNo"].ToString();
                                intr = intr + 1;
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
                        GrdGrnSlMain.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData3.Rows[inti]["GrnNo"].ToString() ==Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim())) && (DtData3.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            {
                                GrdGrnSlMain.Rows.Add();
                                GrdGrnSlMain.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                GrdGrnSlMain.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchPreFix"].ToString();
                                GrdGrnSlMain.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["StartingNo"].ToString();
                                GrdGrnSlMain.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["EndingNo"].ToString();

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
        private void FillLotGrid(DataTable DataTab7, string st)
        {
            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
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
                            if ((DtData7.Rows[intj - 1]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData7.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            //if ((DtData7.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdLot.Rows.Add();
                                GrdLot.Rows[intr].Cells[0].Value = DataTab7.Rows[inti]["LotQty"].ToString();
                                GrdLot.Rows[intr].Cells[1].Value = DataTab7.Rows[inti]["LotNo"].ToString();
                                GrdLot.Rows[intr].Cells[2].Value = DataTab7.Rows[inti]["BarCode"].ToString();                          
                                intr = intr + 1;
                            }
                        }

                       // POTotalQty();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillScheduleGrid(DataTable DataTab2, string st)
        {
            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab2.ToString();
                    if (st == "DtData2")
                    {
                        GridSchedule.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab2.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim())  & (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            {
                                GridSchedule.Rows.Add();
                          
                                GridSchedule.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["SchlNo"].ToString();
                                if (Convert.ToString(DataTab2.Rows[inti]["SchDate"]) == "" || Convert.ToString(DataTab2.Rows[inti]["SchDate"]) == null)
                                {
                                    GridSchedule.Rows[intr].Cells[1].Value = "";
                                }
                                else
                                {
                                    GridSchedule.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab2.Rows[inti]["SchDate"]).ToString("dd/MM/yyyy");
                                }
                                GridSchedule.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["PoNo"].ToString();
                                GridSchedule.Rows[intr].Cells[3].Value = Convert.ToDateTime(DataTab2.Rows[inti]["PoDate"]).ToString("dd/MM/yyyy");
                                GridSchedule.Rows[intr].Cells[4].Value = DataTab2.Rows[inti]["Rate"].ToString();
                                GridSchedule.Rows[intr].Cells[6].Value = DataTab2.Rows[inti]["PndQty"].ToString();
                                GridSchedule.Rows[intr].Cells[7].Value = DataTab2.Rows[inti]["AdvisedQty"].ToString();
                                GridSchedule.Rows[intr].Cells[8].Value = DataTab2.Rows[inti]["ReceivedQty"].ToString();
                                GridSchedule.Rows[intr].Cells[9].Value = DataTab2.Rows[inti]["ConversionWgt"].ToString();
                                GridSchedule.Rows[intr].Cells[10].Value = DataTab2.Rows[inti]["ConversionQty"].ToString();
                                if (DataTab2.Rows[inti]["PoSelect"].ToString() == "1")
                                {
                                    GridSchedule.Rows[intr].Cells[11].Value = true;
                                }
                                else
                                {
                                    GridSchedule.Rows[intr].Cells[11].Value = false;
                                
                                }
                                intr = intr + 1;
                            }
                        }

                        POTotalQty();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillToolGrid(DataTable DataTabTool, string st)
        {
            try
            {
                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) != string.Empty)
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
                            if ((DataTabTool.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()))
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
                TxtGrnDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }



        //private void DisplayPoDetails(string SupplierCode, String ItemCode)
        //{

        //    GridSchedule.Rows.Clear();
        //    String Rate1;
        //    string Dt = "31/03" + "/" + SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4);
        //    DataTable DS = new DataTable();
        //   // DS = BL.SupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode,"","","");
        //    DS = BL.SupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode,txtSecurityNo.Text, "", "");
        //    //DS = BL.SupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode, "", "", "");

        //    int row = DS.Rows.Count;


        //    if (row > 0)
        //    {
        //        GridSchedule.Rows.Clear();
        //        for (int i = 0; i < row; i++)
        //        {
        //            GridSchedule.Rows.Add();
        //            GridSchedule.Rows[i].Cells[0].Value = DS.Rows[i]["ScheduleNo"].ToString();

        //            if (Convert.ToString(DS.Rows[i]["ScheduleDate"]) == "" || Convert.ToString(DS.Rows[i]["ScheduleDate"]) == null || Convert.ToString(DS.Rows[i]["ScheduleDate"]) == "01/01/1900 00:00:00")
        //            {
        //                GridSchedule.Rows[i].Cells[1].Value = "";
        //            }
        //            else
        //            {
        //                GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
        //            }

        //           // GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
        //            GridSchedule.Rows[i].Cells[2].Value = DS.Rows[i]["PoNo"].ToString();
        //            GridSchedule.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                 
        //            //Double Rate = Convert.ToDouble(SW.SWGet_Name("rate", "viwporate", "PoNo", DS.Tables[0].Rows[i]["PoNo"]));
        //            Rate1 = SW.SWGet_NameTwo("Rate", "viwPoAmdRateQty", "PoNo", Convert.ToString(GridSchedule.Rows[i].Cells[2].Value), "Itemcode", ItemCode);
        //            if (Rate1 != "")
        //            {
        //                GridSchedule.Rows[i].Cells[4].Value = Rate1;
        //            }
        //            else
        //            {
        //                GridSchedule.Rows[i].Cells[4].Value = "0.00";
        //            }
        //            GridSchedule.Rows[i].Cells[5].Value = DS.Rows[i]["PndQty"].ToString();
        //            GridSchedule.Rows[i].Cells[6].Value = DS.Rows[i]["PndQty"].ToString();
        //            GridSchedule.Rows[i].Cells[7].Value = DS.Rows[i]["PndQty"].ToString();
        //            GridSchedule.Rows[i].Cells[8].Value = DS.Rows[i]["PndQty"].ToString();
        //            //GridSchedule.Rows[i].Cells[9].Value = DS.Rows[i]["ConversionQty"].ToString();
        //            GridSchedule.Rows[i].Cells[11].Value = true;

        //        }
        //    }
        //}



        private void DisplayPoDetails(string SupplierCode, String ItemCode)
        {

            GridSchedule.Rows.Clear();
            String Rate1;
            string Dt = "31/03" + "/" + SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4);
            DataTable DS = new DataTable();
            // DS = BL.SupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode,"","","");
            DS = BL.SupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode, txtSecurityNo.Text, "", "");
            //DS = BL.SupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode, "", "", "");

            int row = DS.Rows.Count;




            //string UOM = Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value);
            //string PurchaseUOM = Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value);


            //if (UOM == PurchaseUOM)
            //{



                if (row > 0)
                {
                    GridSchedule.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GridSchedule.Rows.Add();
                        GridSchedule.Rows[i].Cells[0].Value = DS.Rows[i]["ScheduleNo"].ToString();

                        if (Convert.ToString(DS.Rows[i]["ScheduleDate"]) == "" || Convert.ToString(DS.Rows[i]["ScheduleDate"]) == null || Convert.ToString(DS.Rows[i]["ScheduleDate"]) == "01/01/1900 00:00:00")
                        {
                            GridSchedule.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                        }

                        // GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                        GridSchedule.Rows[i].Cells[2].Value = DS.Rows[i]["PoNo"].ToString();
                        GridSchedule.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");

                        //Double Rate = Convert.ToDouble(SW.SWGet_Name("rate", "viwporate", "PoNo", DS.Tables[0].Rows[i]["PoNo"]));
                        Rate1 = SW.SWGet_NameTwo("Rate", "viwPoAmdRateQty", "PoNo", Convert.ToString(GridSchedule.Rows[i].Cells[2].Value), "Itemcode", ItemCode);
                        if (Rate1 != "")
                        {
                            GridSchedule.Rows[i].Cells[4].Value = Rate1;
                        }
                        else
                        {
                            GridSchedule.Rows[i].Cells[4].Value = "0.00";
                        }
                        GridSchedule.Rows[i].Cells[5].Value = DS.Rows[i]["PndQty"].ToString();
                        GridSchedule.Rows[i].Cells[6].Value = DS.Rows[i]["PndQty"].ToString();
                        //GridSchedule.Rows[i].Cells[7].Value = DS.Rows[i - Count]["PndQty"].ToString();
                        //GridSchedule.Rows[i].Cells[8].Value = DS.Rows[i - Count]["PndQty"].ToString();
                        GridSchedule.Rows[i].Cells[7].Value = DS.Rows[i]["PndQty"].ToString();
                        GridSchedule.Rows[i].Cells[8].Value = DS.Rows[i]["PndQty"].ToString();
                        //GridSchedule.Rows[i].Cells[9].Value = DS.Rows[i]["ConversionQty"].ToString();
                        GridSchedule.Rows[i].Cells[11].Value = true;


                    }
                }

            //}



            //else
            //{
            //    if (row > 0)
            //    {
            //        GridSchedule.Rows.Clear();
            //        for (int i = 0; i < row; i++)
            //        {
            //            GridSchedule.Rows.Add();
            //            GridSchedule.Rows[i].Cells[0].Value = DS.Rows[i]["ScheduleNo"].ToString();

            //            if (Convert.ToString(DS.Rows[i]["ScheduleDate"]) == "" || Convert.ToString(DS.Rows[i]["ScheduleDate"]) == null || Convert.ToString(DS.Rows[i]["ScheduleDate"]) == "01/01/1900 00:00:00")
            //            {
            //                GridSchedule.Rows[i].Cells[1].Value = "";
            //            }
            //            else
            //            {
            //                GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
            //            }


            //            GridSchedule.Rows[i].Cells[2].Value = DS.Rows[i]["PoNo"].ToString();
            //            GridSchedule.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Rows[i]["PoDate"]).ToString("dd/MM/yyyy");


            //            Rate1 = SW.SWGet_NameTwo("Rate", "viwPoAmdRateQty", "PoNo", Convert.ToString(GridSchedule.Rows[i].Cells[2].Value), "Itemcode", ItemCode);
            //            if (Rate1 != "")
            //            {
            //                GridSchedule.Rows[i].Cells[4].Value = Rate1;
            //            }
            //            else
            //            {
            //                GridSchedule.Rows[i].Cells[4].Value = "0.00";
            //            }
            //            GridSchedule.Rows[i].Cells[5].Value = DS.Rows[i]["PndQty"].ToString();
            //            GridSchedule.Rows[i].Cells[6].Value = DS.Rows[i]["PndQty"].ToString();

            //            string type = SW.SWGet_Name("type", "ConversionQtycheck", "itemcode", txtPoItemCode.Text);


            //            if (type == "Conversion")
            //            {

            //                string ConversionQty = SW.SWGet_Name("ConversionQty", "ConversionQtycheck", "itemcode", txtPoItemCode.Text);

            //                GridSchedule.Rows[i].Cells[7].Value = Convert.ToDouble(DS.Rows[i]["PndQty"].ToString()) * Convert.ToDouble(ConversionQty);
            //                GridSchedule.Rows[i].Cells[8].Value = Convert.ToDouble(DS.Rows[i]["PndQty"].ToString()) * Convert.ToDouble(ConversionQty);

            //                GridSchedule.Rows[i].Cells[11].Value = true;
            //            }

            //            else
            //            {
            //                GridSchedule.Rows[i].Cells[7].Value = DS.Rows[i]["PndQty"].ToString();
            //                GridSchedule.Rows[i].Cells[8].Value = DS.Rows[i]["PndQty"].ToString();
            //                //GridSchedule.Rows[i].Cells[9].Value = DS.Rows[i]["ConversionQty"].ToString();
            //                GridSchedule.Rows[i].Cells[11].Value = true;

            //            }

            //        }
               // }
            //}
        }
        private void DisplayPoDetails1(string SupplierCode, String ItemCode)
        {

           int  Count=GridSchedule.Rows.Count-1;
            String Rate1;
            string Dt = "31/03" + "/" + SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4);
            DataTable DS = new DataTable();
            DS = BL.SupGrnSelect("EditPendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode, Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text), "", "");
           
            int row = DS.Rows.Count;
            int row1 = DS.Rows.Count + Count;

            if (row1 > 0)
            {
                //ridSchedule.Rows.Clear();

                for (int i = Count; i < row1; i++)
                {
                   
                        GridSchedule.Rows.Add();
                        GridSchedule.Rows[i].Cells[0].Value = DS.Rows[i - Count]["ScheduleNo"].ToString();

                        if (Convert.ToString(DS.Rows[i - Count]["ScheduleDate"]) == "" || Convert.ToString(DS.Rows[i - Count]["ScheduleDate"]) == null || Convert.ToString(DS.Rows[i - Count]["ScheduleDate"]) == "01/01/1900 00:00:00")
                        {
                            GridSchedule.Rows[i].Cells[1].Value = "";
                        }
                        else
                        {
                            GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Rows[i - Count]["ScheduleDate"]).ToString("dd/MM/yyyy");
                        }
                        GridSchedule.Rows[i].Cells[2].Value = DS.Rows[i - Count]["PoNo"].ToString();
                        GridSchedule.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Rows[i - Count]["PoDate"]).ToString("dd/MM/yyyy");
                        //if (Convert.ToString(DS.Rows[i - Count]["ScheduleDate"]) == "" || Convert.ToString(DS.Rows[i - Count]["ScheduleDate"]) == null)
                        //{
                        //    GridSchedule.Rows[i].Cells[3].Value = "";
                        //}
                        //else
                        //{
                        //    GridSchedule.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Rows[i - Count]["ScheduleDate"]).ToString("dd/MM/yyyy");
                        //}
                        //Double Rate = Convert.ToDouble(SW.SWGet_Name("rate", "viwporate", "PoNo", DS.Tables[0].Rows[i]["PoNo"]));
                        Rate1 = SW.SWGet_NameTwo("Rate", "viwPoAmdRateQty", "PoNo", Convert.ToString(GridSchedule.Rows[i - Count].Cells[0].Value), "Itemcode", ItemCode);
                        if (Rate1 != "")
                        {
                            GridSchedule.Rows[i].Cells[4].Value = Rate1;
                        }
                        else
                        {
                            GridSchedule.Rows[i].Cells[4].Value = "0.00";
                        }
                        GridSchedule.Rows[i].Cells[5].Value = DS.Rows[i - Count]["PndQty"].ToString();
                        GridSchedule.Rows[i].Cells[6].Value = DS.Rows[i - Count]["PndQty"].ToString();
                        GridSchedule.Rows[i].Cells[7].Value = DS.Rows[i - Count]["PndQty"].ToString();
                        GridSchedule.Rows[i].Cells[8].Value = DS.Rows[i - Count]["PndQty"].ToString();
                    
                }
            }
        }
        private void GrdSupGrn_KeyDown(object sender, KeyEventArgs e)
        
        {
            try
            {
                //if (CmbPoType.Text == "With PO")
                //{
                //    GrdSupGrn.CurrentRow.Cells[3].ReadOnly = true;
                //}
                //else
                //{
                //    GrdSupGrn.CurrentRow.Cells[3].ReadOnly = true;
                //}

                string ItemType = "";

                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupGrn, 0, 13);
                }

                if (GrdSupGrn.CurrentCell.ColumnIndex>3)
                {
                    ChkPndQty();
                }

               //*  tool   *
                if ((GrdSupGrn.CurrentCell.ColumnIndex == 5 && e.KeyCode == Keys.Enter))
                {

                    if (GrdSupGrn.CurrentRow.Cells[0].Value.ToString() != "" && GrdSupGrn.CurrentRow.Cells[0].Value != null)
                    {
                        string a = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                        string b = a.Substring(a.Length - 12, 2);
                        if (b == "TO")
                        {


                            if ((GrdSupGrn.CurrentCell.ColumnIndex == 5 && Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[5].Value) > 0))
                            {
                                Paneltool.Visible = true;
                                Paneltool.BringToFront();

                                TxtItem.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                                TxtItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[2].Value);
                                Txtqty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[5].Value);
                                // txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);

                                if (StrAction == "Update" && DtDataTool.Rows.Count > 0)
                                {

                                    FillToolGrid(DtDataTool, "DtDataTool");
                                }
                                else
                                {
                                        
                      
                                    int SINo1;
                                    DataTable dt = new DataTable();
                                    dt = BL.SupGrnSelect("MAXTOOL", "", "", "",TxtItem.Text, "", "", "");
                                    int row = dt.Rows.Count;
                                    if (row > 0)
                                    {
                                        SINo1 = 1 + Convert.ToInt16(dt.Rows[0]["Inco"].ToString());
                                    }
                                    else
                                    {
                                        SINo1 = 1;
                                    }
                                    //SINo1 = SW.SWGetMaxCode("Tbl_SupGrnTool", "SlNo", "", "", "", "");
                                    Grdtool.Rows.Clear();
                                    for (int i = 0; i <= Convert.ToDouble(Txtqty.Text)-1; i++)
                                    {
                                        Grdtool.Rows.Add();

                                        Grdtool.Rows[i].Cells[0].Value = Convert.ToString(TxtItem.Text) + "-" + string.Format("{0:D3}", i + SINo1);
                                        Grdtool.Rows[i].Cells[1].Value = 1.0000;
                                        Grdtool.Rows[i].Cells[2].Value = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                                    }

                                }
                            }
                        }
                    }
                }
                // tool end *

                if ((GrdSupGrn.CurrentCell.ColumnIndex == 6 && e.KeyCode == Keys.Enter))
                {

                    if (GrdSupGrn.CurrentRow.Cells[0].Value.ToString() != "" && GrdSupGrn.CurrentRow.Cells[0].Value != null)
                    {

                        if ((GrdSupGrn.CurrentCell.ColumnIndex == 6 && Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[5].Value) > 0))
                        {

                            if (CmbPoType.Text == "With PO")
                            {

                                PanelPoVsSchedule.Visible = true;
                                PanelPoVsSchedule.BringToFront();

                                txtPoItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                                txtPoItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[2].Value);
                                txtAdvisedQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);
                                txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[5].Value);


                                if (BtnSubmit.Text == "&Submit" || StrAction == "Save")
                                {
                                    DisplayPoDetails(TxtSupCode.Text, txtPoItemCode.Text);
                                }


                                if (StrAction == "Update" && DtData2.Rows.Count > 0)
                                {

                                    FillScheduleGrid(DtData2, "DtData2");
                                }
                                if (StrAction == "Update" && DtData7.Rows.Count > 0)
                                {

                                    FillLotGrid(DtData7, "DtData7");
                                }

                            }

                            else
                            {
                                ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value), "", "", "", "");

                                if (ItemType == "Yes")
                                {
                                    PnlGrnserial.Visible = true;
                                    PnlGrnserial.BringToFront();

                                    TxtSlItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                                    TxtSlItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[2].Value);
                                    TxtSlQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);
                                    GrdGrnSlMain.Rows.Clear();

                                    if (StrAction == "Update")
                                    {
                                        if (DtData3.Rows.Count > 0)
                                        {
                                            FillSerialNoGridMain(DtData3, "DtData3");
                                        }

                                        if (DtData4.Rows.Count > 0)
                                        {
                                            FillSerialNoGrid(DtData4, "DtData4");
                                        }
                                    }

                                }



                            }

                        }
                    }



                }
                else
                {
                    if (StrAction == "Update" && DtData7.Rows.Count > 0)
                    {

                        FillLotGrid(DtData7, "DtData7");
                    }
                }

                
                if (e.KeyCode == Keys.F1)
                {
                     
                         
                             
                    if (GrdSupGrn.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.ShowDialog(this);
                    }
                             
                         
                    
                }
                else if (e.KeyCode == Keys.F2)
                {
                    if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        InnerDataDelete(DtData2, Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
                        SW.STRowDeleteNew(GrdSupGrn);
                    }
                }

                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSupGrn.Rows.Insert(GrdSupGrn.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdSupGrn);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
            
        private void TxtSupCode_Leave(object sender, EventArgs e)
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
       
        private void TxtScheNo_Leave(object sender, EventArgs e)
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
        
        private void TxtPurOrdNo_Leave(object sender, EventArgs e)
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
                       
        //private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (BtnSubmit.Text == "&Submit")
        //        {
        //            Callsearch("Supplier");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
        //            FrmV.Show(this);
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
       
        //private void TxtSupCode_Enter(object sender, EventArgs e)
        //{
        //    try
        //    {
        //        if (BtnSubmit.Text == "&Submit")
        //        {
        //            SW.VisibleF1Hlp(LblS2, LblHelp, 0);
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
              
        //private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        //{
        //    try
        //    {
        //        if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
        //        {
        //            Callsearch("Supplier");
        //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
        //            FrmV.Show(this);
        //            e.Handled = true;
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
      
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
       
      
      
        
        private void DTP4_ValueChanged(object sender, EventArgs e)
        {

        }
        
        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtBillDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void LotNoRequired()
        {
         
            string a=SW.SWGet_Name("LotNoRequired","Tbl_ItemHd","ItemCode",Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
            if (a == "Yes")
            {
                // if(Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)=SW.SWGet_Name("LotNoRequired","Tbl_ItemHd","ItemCode",Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
               // if (GrdSupGrn.CurrentCell.ColumnIndex == 9)
                {

                    PnlLot.Visible = true;
                    PnlLot.BringToFront();
                    TxtLotItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                    TxtlotItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[2].Value);
                    TxtLotQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[5].Value);

                    if (DtData7.Rows.Count >= 0)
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
       
        private void GrdSupGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                    if (GrdSupGrn.RowCount > 1)
                    {
                        LblDelRow.Visible = true;
                        LblInnRow.Visible = true;
                    }
                    else
                    {
                        LblDelRow.Visible = false;
                        LblInnRow.Visible = false;
                    }

                    if (GrdSupGrn.CurrentCell.ColumnIndex>=3)
                    {
                        ChkPndQty();
                    }
                    //LotNoRequired();
                    //LotQty();

                }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void GrdSupGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if ((GrdSupGrn.CurrentCell.ColumnIndex>4 && Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[5].Value) > 0))
                {
                    ChkPndQty();
                }
                //LotNoRequired();
                //LotQty();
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
                e.Handled = true;

                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWDate(keyascii, TxtGrnDate);
                    //    }
                    //    else
                    //    {
                    //        e.Handled = false;
                    //    }
                    //}
                    //else
                    //{
                    //    e.Handled = true;
                    //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }                    
        }
        
       
        
       
        private void TxtDcDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDcDate);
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
       
        private void TxtBillDate_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

           
        }

        private void TxtGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if ((TxtGrnNo.Text != "") && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_SupGrnHd", "GrnNo", TxtLocationCode.Text+""+ TxtGrnNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtGrnNo.Text = "";
                        TxtGrnNo.Focus();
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

        private void TxtDcNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtDcNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    Tmpvar();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    Tmpvar1();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void Tmpvar()
        {
            String Tmpvar = "";
            Tmpvar = SW.SWGetTblFldExa("DcNo", "Tbl_SupGrnHd", "SupplierCode", TxtSupCode.Text, "AccYear", TxtAccYear.Text, "DCNo", TxtDcNo.Text,"LocationCode",TxtLocationCode.Text,"","");
            if (Tmpvar != "")
            {
                if (MessageBox.Show("This DC No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                {
                    TxtDcNo.Clear();
                    TxtDcNo.Focus();
                }
            }
        }

        private void Tmpvar1()
        {
            String Tmpvar1 = "";
            Tmpvar1 = SW.SWGetTblFldExa("Billno", "Tbl_SupGrnHd", "SupplierCode", TxtSupCode.Text, "AccYear", TxtAccYear.Text, "BillNo", TxtBillNo.Text, "LocationCode", TxtLocationCode.Text, "", "");
            if (Tmpvar1 != "")
            {
                if (MessageBox.Show("This Bill No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                {
                    TxtBillNo.Clear();
                    TxtBillNo.Focus();
                }
            }
        }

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
                if (TxtGrnDate.Text.Length < 10)
                {
                    SW.IsDate(TxtGrnDate.Text);
                    TxtGrnDate.Clear();
                    TxtGrnDate.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    
        private void TxtPurOrdDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblPoType, lbldate1, 0);
                lbldate1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

      

        private void TxtDcDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate1.Visible = false;
                if (TxtDcDate.Text != "")
                {
                    if (TxtDcDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtDcDate.Text);
                        TxtDcDate.Clear();
                        TxtDcDate.Focus();
                    }
                    else if (TxtDcDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("DC Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtDcDate.Text), "GRN Date") == false)
                        {
                            TxtDcDate.Text = "";
                            TxtDcDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP5, lbldate1, 0);
                lbldate1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtBillDate_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate1.Visible = false;
                if (TxtBillDate.Text != "")
                {
                    if (TxtBillDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtBillDate.Text);
                        TxtBillDate.Clear();
                        TxtBillDate.Focus();
                    }
                    else if (TxtBillDate.Text != "")
                    {
                        if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtBillDate.Text), "GRN Date") == false)
                        {
                            TxtBillDate.Text = "";
                            TxtBillDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
        {

        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtBillDate.Text), "GRN Date") == false)
                    {
                        TxtBillDate.Text = "";
                        TxtBillDate.Focus();
                    }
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

        //private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
        //{
        //    try
        //    {
        //        if (e.KeyCode != Keys.Escape)
        //        {
        //            int keyCode = (int)Keys.F1;
        //            if ((int)e.KeyCode == keyCode)
        //            {
        //                Callsearch("Supplier");
        //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
        //                FrmV.Show(this);
        //            }
        //            else
        //            {
        //                e.SuppressKeyPress = false;
        //                e.Handled = true;
        //            }
        //        }
        //        e.Handled = true;
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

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
                SW.SetFunctionalrights("Stores", "Supplier GRN");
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
                    if (SW.ChkRepeatData("Tbl_SupGrnHd", "GrnNo", Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text)))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    if (SW.ChkReverseData("This GRN No", "TBL_SUPPINSPHD", "GRNNo", Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text), "", "", "Supplier Inspection") == false)
                    {
                        StrAction = "Update";
                        return;
                    }
                    else
                    {
                        StrAction = "Update";
                    }
                }
                if (GateinwardApplicable == "NO")
                {
                    txtSecurityNo.Tag = "O";
                    txtSecurityDt.Tag = "O";
                }
                if (SW.ValidateForm(this))
                {

                    ChkPndQty();
                    FullShortage();
                    if (ChkQty() == false)
                    {
                        return;
                    }

                    if (CmbPoType.Text =="With PO")
                    {
                        //if (SW.SWGridValidate(GridSchedule) == false)
                        //{
                        //    return;
                        //}

                        if (ChkInnerGridSuppQty(DtData2) == false)
                        {
                            return;
                        }
                    }
                    //if (SW.SWGridValidate(GrdLot))
                    //{
                    if (ChkInnerQty() == false)
                    {
                        return;
                    }  

                        if (SW.SWGridValidate(GrdSupGrn))
                        {

                            //if (SW.SWGridValidate(GrdLot))
                            //{
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                                SW.SWFormButtonStatus(this, StrAction);
                                StrAction = "Save";
                                BtnSubmit.Text = "&Submit";
                                GrdSupGrn.Rows.Clear();
                                SW.SWCntrlsClear(this);
                                DataTableClear();
                                FillGrid();
                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                CodeGen();
                                GrdInnGRN.Rows.Clear();
                                GrdGrnSerial.Rows.Clear();
                                TxtLocationCode.Focus();
                                LotSerialNoGeneration();
                            }
                            // }
                        }
                   // }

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
                    SW.SetFunctionalrights("Stores", "Supplier GRN");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                 
                    GrdSupGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);                              
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                   // FillGrid();
                    TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                   
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    GrdInnGRN.Rows.Clear();
                    GrdGrnSerial.Rows.Clear();
                    TxtLocationCode.Focus();
                    CmbPoType.Enabled = true;
                    PnlLot.Visible = false;
                    PnlLot.SendToBack();
                    LotSerialNoGeneration();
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
                TxtslocationCode.Clear();
                TxtsLocationName.Clear();
                TxtsSuppCode.Clear();
                TxtsSuppName.Clear();
                TxtsItemCode.Clear();
                TxtsItemName.Clear();
                FillGrid1();
                filter();
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3,Dtp6);
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

            if (TxtSGrnNo.Text == "Press F1 For Choose")
            {
                TxtSGrnNo.Text = "";
                TxtSGrnNo.ForeColor = Color.Gray;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
            if (TxtSGrnNo.Text.Length == 0)
            {
                TxtSGrnNo.Text = "Press F1 For Choose";
                TxtSGrnNo.ForeColor = Color.Gray;

            }
        }

        private void TxtSGrnNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    GrdOperation.Rows.Clear();
            //    if (TxtSGrnNo.Text != "")
            //    {
            //        DataSet DS = new DataSet();
            //        DS = BL.SupGrnSelect("SelectHd",TxtSGrnNo.Text,"","",""); 
            //        int row = DS.Tables[0].Rows.Count;
            //        if (row > 0)
            //        {
            //            for (int i = 0; i < row; i++)
            //            {
            //                GrdOperation.Rows.Add();
            //                GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
            //                GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
            //                GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["SupplierName"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["SupplierName"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Supplier GRN");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value);


                        string[] no = sp.Split('/');
                        TxtGrnNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        CmbPoType.Enabled = false;
                       // DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value));

                        DisplaySchedule("", sp.ToString());
                        DisplaySerialNoMain("", sp.ToString());
                        //DisplaySerialNo("SelectInner2", sp.ToString());
                        DisplayPacking("SelectInner", sp.ToString());
                        DisplayLot("SelectLot", sp.ToString());
                        DisplayTool("SelectTool", sp.ToString());
                        TbSupGrn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TxtSupCode.Focus();
                        CalculateTotal();
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value));
                        //FillInnerGrid();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        if (SW.ChkReverseData("This GRN No", "TBL_SUPPINSPHD", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "", "", "Supplier Inspection"))
                        {
                            SW.SetFunctionalrights("Stores", "Supplier GRN");
                            if (MdlAuto.StrDelete == "0")
                            {
                                MessageBox.Show("Delete not allowed", CompanyName);
                                return;
                            }

                            StrAction = "Delete";
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SupGrnDelete("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "", "", "","","","");
                                StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                if (StrDeleteErrorResult == "547")
                                {
                                    MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                }
                                else if (StrDeleteErrorResult == "No Error")
                                {
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    TxtSGrnNo.Clear();
                                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                                    FillGrid();
                                    filter();
                                    CmbPoType.Enabled = true;
                                    TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");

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
                    CmbPoType.Enabled = true;
                    StrAction = "Save";
                    FillGrid();
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, Dtp6);
                    filter();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtGrnNo.ReadOnly = true;
                    PnlLot.Visible = false;
                    GrdLot.SendToBack();

                }
                else
                {
                    if (StrAction == "Cancel")
                    {                       
                        GrdSupGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        CmbPoType.Enabled = true;
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        TxtGRNTime.Text = DateTime.Now.ToString("hh:mm tt");
                        GrdLot.SendToBack();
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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

        private void GrdSupGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                    if (GrdSupGrn.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                            FrmV.ShowDialog(this);
                           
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
        

        private void GrdSupGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GrdSupGrn.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.ShowDialog(this);
                    }
                if (GrdSupGrn.CurrentCell.ColumnIndex > 3)
                {
                    ChkPndQty();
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

        private void GrdSupGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            //if (GrdSupGrn.CurrentCell.ColumnIndex == 16)
            //{
            //    PnlGrnPacking.Visible = true;
            //    PnlGrnPacking.BringToFront();
            //    GrdInnGRN.Rows.Clear();
            //    TxtRecQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[13].Value);

            //    if (DtData1.Rows.Count >0)
            //    {

            //        FillPackingGrid(DtData1, "DtData1");
            //    }
            //}

            //if (GrdSupGrn.CurrentCell.ColumnIndex == 18)
            //{
            //    PnlGrnserial.Visible = true;
            //    PnlGrnserial.BringToFront();
            //    GrdGrnSerial.Rows.Clear();
            //    TxtMaterialCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value);
            //    TxtMaterialName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[9].Value);
            //    //TxtLocCode.Text = TxtLocationCode.Text;
            //    TxtQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[14].Value);

            //    if (StrAction == "Update")
            //    {

            //        if (DtData2.Rows.Count > 0)
            //        {
            //            FillSerialNoGrid(DtData2, "DtData2");
            //        }
            //    }
            //}           

        }

       
        private void InnerDataDelLot(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData7.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData7.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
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

        private void InnerDataDelSchedule(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData2.Rows[j - 1]["GrnNo"].ToString() == InvNo &&  DtData2.Rows[j - 1]["ItemCode"].ToString() ==Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value) ))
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

        private void InnerDataDelMainSl(DataTable DT1,string ItemCode)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData3.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData3.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(ItemCode)))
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

        private void InnerDataDelSerialNo(DataTable DT1,string ItemCode)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData4.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData4.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(ItemCode)))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void InnerDataDelPacking(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData5.Rows[j - 1]["GrnNo"].ToString() == InvNo &&  DtData5.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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
      

        private void LotSerialNoGeneration()
        {
            DataTable Dt = new DataTable();
            Dt = BL.GetMaxLotNo();
            Max_Lot = Convert.ToInt32(Dt.Rows[0]["SlNo"].ToString());
        }

        public void ReadLotTable()
        {
            InnerDataDelLot(DtData7);
            for (int i = 0; i < GrdLot.RowCount - 1; i++)
            {
               
                   Max_Lot = Max_Lot + 1;
                //if (Convert.ToBoolean(GrdLot.Rows[i].Cells[11].Value) == true)
                //{
                   int SINo;
                   SINo = SW.SWGetMaxCode("Tbl_SupGrnLot", "SlNo", "", "", "", "");
                   string aa = Convert.ToString(string.Format("{0:D5}", Max_Lot));
                    string a = SW.SWDateNow().ToString("yyyy").Substring(2,2);
               
                    string BarCode;
                    BarCode = Convert.ToString("G" + TxtLocationCode.Text + "" + a + "" + aa);
                                   
                    DRow7 = DtData7.NewRow();
                    DRow7["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                    DRow7["LotQty"] = Convert.ToDouble(GrdLot.Rows[i].Cells[0].Value);
                    DRow7["LotNo"] = Convert.ToString(GrdLot.Rows[i].Cells[1].Value);
                    DRow7["BarCode"] = BarCode.ToString();
                    DRow7["SlNo"] = Max_Lot;
                    DRow7["ItemCode"] = TxtLotItemCode.Text;
                    DtData7.Rows.Add(DRow7);
                    DtAllocate7 = DtData7;
                    //GrnNo1();
                //}
            }

        }

        public void ReadPoTable()
        {
            InnerDataDelSchedule(DtData2);
            for (int i = 0; i < GridSchedule.RowCount - 1; i++)
            {
                if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[11].Value) == true)
                {


                    string PoSelect = "0";
                    DRow2 = DtData2.NewRow();
                    DRow2["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                    DRow2["ItemCode"] = Convert.ToString(txtPoItemCode.Text);
                    DRow2["SchlNo"] = Convert.ToString(GridSchedule.Rows[i].Cells[0].Value);

                    DRow2["SchDate"] = Convert.ToString(GridSchedule.Rows[i].Cells[1].Value);
                    DRow2["PoNo"] = Convert.ToString(GridSchedule.Rows[i].Cells[2].Value);
                    DRow2["PoDate"] = Convert.ToString(GridSchedule.Rows[i].Cells[3].Value);
                    //DRow2["SchlNo"] = Convert.ToString(GridSchedule.Rows[i].Cells[2].Value);
                    //DRow2["SchDate"] = Convert.ToString(GridSchedule.Rows[i].Cells[3].Value);
                    DRow2["Rate"] = Convert.ToString(GridSchedule.Rows[i].Cells[4].Value);
                    DRow2["SchQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[5].Value);
                    DRow2["PndQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[6].Value);
                    DRow2["AdvisedQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[7].Value);
                    DRow2["ReceivedQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[8].Value);
                    DRow2["ConversionWgt"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[9].Value);
                    DRow2["ConversionQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[10].Value);
                    DRow2["Amount"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[12].Value);
                    if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[11].Value) == true)
                    {
                        PoSelect = "1";
                    }

                    DRow2["PoSelect"] = PoSelect;
                    DRow2["SlNO"] = Convert.ToInt32(i + 1);
                    DRow2["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
            }

        }

         public void ReadMainSerialNo(string ItemCode)
         {
             InnerDataDelMainSl(DtData3, ItemCode);
             for (int i = 0; i < GrdGrnSlMain.RowCount - 1; i++)
             {
                 DRow3 = DtData3.NewRow();
                 DRow3["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                 DRow3["ItemCode"] = Convert.ToString(ItemCode);
                 DRow3["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                 DRow3["MfgLocationCode"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[0].Value);
                 DRow3["BatchPreFix"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                 DRow3["StartingNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[2].Value);
                 DRow3["EndingNo"] = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[3].Value);
                 DRow3["SlNO"] = Convert.ToInt32(i + 1);
                 DRow3["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);
                 DtData3.Rows.Add(DRow3);
                 DtAllocate3 = DtData3;
             }
         }


         public void ReadSerialNo(string ItemCode)
         {
             InnerDataDelSerialNo(DtData4,ItemCode);
             for (int i = 0; i < GrdGrnSerial.RowCount - 1; i++)
             {
                 DRow4 = DtData4.NewRow();
                 DRow4["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                 DRow4["ItemCode"] = Convert.ToString(ItemCode);
                 DRow4["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                 DRow4["MfgLocationCode"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[0].Value);
                 DRow4["BatchNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[1].Value);
                 DRow4["BatchQty"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[2].Value);
                 DRow4["SerialNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[3].Value);
                 DRow4["BSlNo"] = Convert.ToString(GrdGrnSerial.Rows[i].Cells[4].Value);
                 DRow4["SlNO"] = Convert.ToInt32(i + 1);
                 DRow4["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);
                 DtData4.Rows.Add(DRow4);
                 DtAllocate4 = DtData4;
             }
         }


         public void ReadPacking()
         {
             InnerDataDelPacking(DtData5);
             for (int i = 0; i < GrdInnGRN.RowCount - 1; i++)
             {
                 DRow5 = DtData5.NewRow();
                 DRow5["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                 DRow5["NOC"] = Convert.ToString(GrdInnGRN.Rows[i].Cells[0].Value);
                 DRow5["PPCQty"] = Convert.ToString(GrdInnGRN.Rows[i].Cells[1].Value);
                 DRow5["TotalQty"] = Convert.ToString(GrdInnGRN.Rows[i].Cells[2].Value);
                 DRow5["ItemCode"] = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                 DRow5["SlNo"] = Convert.ToInt32(i + 1);
                 DRow5["RowNo"] = Convert.ToInt32(GrdSupGrn.CurrentRow.Index + 1);

                 DtData5.Rows.Add(DRow5);
                 DtAllocate5 = DtData5;
             }
         }

         public void ReadTool()
         {
             InnerDataDelPacking(DtDataTool);
             for (int i = 0; i < Grdtool.RowCount - 1; i++)
             {
                 DRowTool = DtDataTool.NewRow();
                 DRowTool["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                 DRowTool["ItemCode"] = Convert.ToString(Grdtool.Rows[i].Cells[0].Value);
                 DRowTool["Qty"] = Convert.ToString(Grdtool.Rows[i].Cells[1].Value);
                 DRowTool["SampleItem"] = Convert.ToString(Grdtool.Rows[i].Cells[2].Value);
                 DRowTool["SlNo"] = Convert.ToInt32(i + 1);
                 DRowTool["RowNo"] = Convert.ToInt32(Grdtool.CurrentRow.Index + 1);

                 DtDataTool.Rows.Add(DRowTool);
                 DtAllocateTool = DtDataTool;
             }
         }


        private void btnOk_Click(object sender, EventArgs e)
        {
            double toatl = 0.00;
            toatl = Convert.ToDouble(TxtTot.Text);
            if (toatl ==Convert.ToDouble(TxtPQty.Text))
            {
                ReadPacking();
                PnlGrnPacking.Visible = false;
                
            }
            else
            {
                MessageBox.Show("TotalQty Not Same Received Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                GrdInnGRN.Rows.Clear();
            }
        }

        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            PnlGrnPacking.Visible = false;
            PnlGrnserial.Visible = false;
        }

        private void GrdInnGRN_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdInnGRN);
        }

        private void GrdInnGRN_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0,TotQty=0.00;
            for (int i = 0; i < GrdInnGRN.Rows.Count; i++)
            {
                    dblTotal = (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[0].Value)) * (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[1].Value));
                    GrdInnGRN.Rows[i].Cells[2].Value = dblTotal;
                    TotQty = TotQty + dblTotal;
               
            }
       
            TxtTot.Text = TotQty.ToString();
             
        }

        private void GrdInnGRN_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0, TotQty = 0;


            for (int i = 0; i < GrdInnGRN.Rows.Count; i++)
            {
                 

                dblTotal = (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[0].Value)) * (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[1].Value));
                GrdInnGRN.Rows[i].Cells[2].Value = dblTotal;
                TotQty = TotQty + Convert.ToDouble(GrdInnGRN.Rows[i].Cells[2].Value);
                //}
            }
             

            TxtTot.Text = TotQty.ToString();
             
        }

        private void GrdInnGRN_Validated(object sender, EventArgs e)
        {
            double dblTotal = 0, TotQty = 0;


            for (int i = 0; i < GrdInnGRN.Rows.Count; i++)
            {
                 

                dblTotal = (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[0].Value)) * (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[1].Value));
                GrdInnGRN.Rows[i].Cells[2].Value = dblTotal;
                TotQty = TotQty + dblTotal;
                
            }
            

           TxtTot.Text = TotQty.ToString();
        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {

            if (SW.SWGridValidate(GrdGrnSlMain))
            {
                if (TxtSlItemCode.Text != "")
                {


                    string Location = "", Batch = "";
                    double StartNo = 0.0, EndNo = 0.0;

                    if (TxtSerialNoTotal.Text == "")
                    {
                        TxtSerialNoTotal.Text = "0.0";
                    }



                    if (Math.Round(Convert.ToDouble(TxtSlQty.Text), 0) == Math.Round(Convert.ToDouble(TxtSerialNoTotal.Text), 0))
                    {

                        GrdGrnSerial.Rows.Clear();
                        for (int i = 0; i < GrdGrnSlMain.RowCount - 1; i++)
                        {
                            Location = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[0].Value);
                            Batch = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                            StartNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[2].Value);
                            EndNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[3].Value);



                            if (ChkInnerSerialNo() == false)
                            {
                                return;
                            }


                            DataSet DS = new DataSet();
                            int SlCount = 0;


                            string GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtSlItemCode.Text);
                            DS = BL.InvoiceDatas("ChkSlNoIn", TxtLocationCode.Text, "", TxtSlItemCode.Text, Batch, StartNo, EndNo, GroupCode, "", Location);
                            int row = DS.Tables[0].Rows.Count;
                            if (row > 0)
                            {
                                if (DS.Tables[0].Rows[0]["SlCount"] != DBNull.Value)
                                {
                                    SlCount = Convert.ToInt16(DS.Tables[0].Rows[0]["SlCount"]);
                                }
                            }


                            if (SlCount > 0)
                            {
                                MessageBox.Show("Already Inwarded This Row No --> " + Convert.ToInt16(i + 1) + " ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                return;

                            }



                            GenerateSerialNo(Location, Batch, StartNo, EndNo);

                        }


                        ReadMainSerialNo(TxtSlItemCode.Text);
                        ReadSerialNo(TxtSlItemCode.Text);



                        PnlGrnserial.Visible = false;


                        ////TxtPItemCode.Text = TxtSlItemCode.Text;
                        ////TxtPItemName.Text = TxtSlItemName.Text;
                        ////TxtPQty.Text = TxtSlQty.Text;

                        ////if (DtData5.Rows.Count > 0)
                        ////{
                        ////    FillPackingGrid(DtData5, "DtData5");
                        ////}


                    }
                    else
                    {
                        MessageBox.Show("Received Qty and SerialNo Qty Mismatchhed", SW.strCompanyName, MessageBoxButtons.OKCancel, MessageBoxIcon.Warning);
                        return;
                    }


                }
                else
                {
                    MessageBox.Show("Item Code Should Not Be Empty", SW.strCompanyName, MessageBoxButtons.OKCancel, MessageBoxIcon.Error);
                    return;
                }
            }

        }


        private bool ChkInnerSerialNo()
        {

            bool ChkQty = true;


            DataSet DS = new DataSet();
            string MfgLocation = "", BatchNo = "", GroupCode = "";
            double StNo = 0.0, EndNo = 0.0;

            for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
            {


                MfgLocation = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[0].Value);
                BatchNo = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtSlItemCode.Text);
                StNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[2].Value);
                EndNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[3].Value);

            
                DS = BL.SupplierGrnInnerSlNo(TxtLocationCode.Text+""+TxtGrnNo.Text+"/"+TxtAccYear.Text,TxtLocationCode.Text,MfgLocation,BatchNo,GroupCode,StNo,EndNo,DtData4,"InnerChk");

                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["Result"]) == "OK")
                    {
                        ChkQty = true;
                    }
                    else
                    {
                        MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        ChkQty = false;
                    }
                }
            }
            return ChkQty;
        }

        private void GenerateSerialNo(String Location, String BatchNo, double StartingNo, double EndingNo)
        {
            try
            {
                
                double RangeCount = 0;
                int RowCount = 0;
                RangeCount = (Convert.ToDouble(EndingNo) - Convert.ToDouble(StartingNo))+1;
                RowCount = GrdGrnSerial.RowCount;

                if (RowCount == 0)
                {
                    GrdGrnSerial.Rows.Clear();
                }
                int i = 0;
                if (RangeCount > 0)
                {
                    while (i < RangeCount )
                    {
                        RowCount = GrdGrnSerial.RowCount;
                        GrdGrnSerial.Rows.Add();
                        GrdGrnSerial.Rows[RowCount - 1].Cells[0].Value = Convert.ToString(Location);
                        GrdGrnSerial.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(BatchNo);
                        GrdGrnSerial.Rows[RowCount - 1].Cells[2].Value = "1";
                        GrdGrnSerial.Rows[RowCount - 1].Cells[3].Value = Convert.ToString(Location) + "-" + BatchNo + "-" + (Convert.ToDouble(StartingNo) + Convert.ToDouble(i));
                        GrdGrnSerial.Rows[RowCount - 1].Cells[4].Value = (Convert.ToDouble(StartingNo) + Convert.ToInt16(i));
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


        private void GrdGrnSerial_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdGrnSerial);
        }


        private void calculate()
        {

            Double _ReceivedQty, _AcceptedQty, _RejectedQty, _PndQty, _DcQty;
            for (int i = 0; i < GrdSupGrn.RowCount - 1; i++)
            {
                _PndQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[12].Value);
                _DcQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[13].Value);
                _ReceivedQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[14].Value);
                _AcceptedQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[15].Value);
                _RejectedQty = Convert.ToDouble(_ReceivedQty - _AcceptedQty);

                if (CmbPoType.Text == "With PO")
                {

                    if (_ReceivedQty > _PndQty)
                    {
                        MessageBox.Show("Received Quantity should not be greater than Pending Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdSupGrn.Rows[i].Cells[14].Value = "";
                    }
                }
                if (_AcceptedQty > _ReceivedQty)
                {
                    MessageBox.Show("Accepted Quantity should not be greater than Received Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdSupGrn.Rows[i].Cells[15].Value = "";
                }
                GrdSupGrn.Rows[i].Cells[16].Value = Convert.ToDouble(_RejectedQty);
            }

        
        }

        //private void ChkClear_Click(object sender, EventArgs e)
        //{

        //    if (ChkClear.Checked == true)
        //    {
        //        GrdGrnSerial.Rows.Clear();
        //    }


        //}

        //private void ChkClear_CheckedChanged(object sender, EventArgs e)
        //{
        //    if (ChkClear.Checked == true)
        //    {
        //        GrdGrnSerial.Rows.Clear();
        //    }
        //}

        private void GrdInnGRN_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            double dblTotal = 0, TotQty = 0.00;
            for (int i = 0; i < GrdInnGRN.Rows.Count; i++)
            {
                dblTotal = (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[0].Value)) * (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[1].Value));
                GrdInnGRN.Rows[i].Cells[2].Value = dblTotal;
                TotQty = TotQty + dblTotal;

            }

            TxtTot.Text = TotQty.ToString();
        }

        private void GrdInnGRN_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            double dblTotal = 0, TotQty = 0.00;
            for (int i = 0; i < GrdInnGRN.Rows.Count; i++)
            {
                dblTotal = (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[0].Value)) * (Convert.ToDouble(GrdInnGRN.Rows[i].Cells[1].Value));
                GrdInnGRN.Rows[i].Cells[2].Value = dblTotal;
                TotQty = TotQty + dblTotal;

            }

            TxtTot.Text = TotQty.ToString();
        }

        private void BtnSchOk_Click(object sender, EventArgs e)
        {

         
            string ItemType="";
               string UOM = Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value);
            string PurchaseUOM = Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value);


            if (UOM == PurchaseUOM)
            {

             if ((Convert.ToDouble(txtAdvisedQty.Text) != Convert.ToDouble(txttotAdvqty.Text)))
             {
                MessageBox.Show("Advised Qty and Total Advised Qty Not equal ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                GrdInnGRN.Rows.Clear();
                return;
             }

             if ((Convert.ToDouble(txtPoQty.Text) != Convert.ToDouble(txtTotalPoQty.Text)))
             {
                MessageBox.Show("Received Qty and Total  Receivec Qty Not equal ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                GrdInnGRN.Rows.Clear();
                return;
             }
            }

            else
            {


            }

            if ((Convert.ToDouble(txtPoQty.Text) == Convert.ToDouble(txtTotalPoQty.Text))) 
            {

                for (int i = 0; i < GridSchedule.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[11].Value) == true)
                    {
                        if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value) != Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value))
                        {
                            if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value) != "")
                            {
                                //if (Convert.ToDouble(GridSchedule.Rows[i].Cells[10].Value) == 0)
                                //{
                                //    MessageBox.Show("Conversion Qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                //    return;
                                //}
                            }
                        }

                        if (Convert.ToString(GridSchedule.Rows[i].Cells[1].Value) != "")
                        {
                            if (SW.EntryDtChkGrt("PO  Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(GridSchedule.Rows[i].Cells[1].Value), "Grn Date") == false)
                            {
                                return;
                            }
                        }
                    }
                }    
                
                    InnerDataDelSchedule(DtData2);
                    ReadPoTable(); 

                    PanelPoVsSchedule.Visible = false;
                    PnlGrnPacking.Visible = false;

                    ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(txtPoItemCode.Text), "", "", "", "");

                    //if (ItemType == "Yes")
                    //{
                    //    PnlGrnserial.Visible = true;
                    //    PnlGrnserial.BringToFront();

                    //    TxtSlItemCode.Text = txtPoItemCode.Text;
                    //    TxtSlItemName.Text = txtPoItemName.Text;
                    //    TxtSlQty.Text = txtPoQty.Text;
                    //    GrdGrnSlMain.Rows.Clear();

                    //    if (StrAction == "Update")
                    //    {
                    //        if (DtData3.Rows.Count > 0)
                    //        {
                    //            FillSerialNoGridMain(DtData3, "DtData3");
                    //        }


                    //        if (DtData4.Rows.Count > 0)
                    //        {
                    //            FillSerialNoGrid(DtData4, "DtData4");
                    //        }
                    //    }

                    //}


                    foreach (DataGridViewRow dgvrow in GrdSupGrn.Rows)
                    {
                        GrdSupGrn.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
                    }

            }

            double sum = 0.00;
            for (int i = 0; i < DtData2.Rows.Count; i++)
            {
                if (Convert.ToString(DtData2.Rows[i]["Amount"]) != "")
                {
                    sum += Convert.ToDouble(DtData2.Rows[i]["Amount"]);
                }
            }
            TxtGRNValue.Text = sum.ToString("0.00");   
             
            
        }
        
        private void GrdSupGrn_CellDoubleClick_1(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSupGrn_CellEnter_1(object sender, DataGridViewCellEventArgs e)
        {

        }

      
        private void GrdSupGrn_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (GrdSupGrn.CurrentCell.ColumnIndex == 8 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                    FrmV.ShowDialog(this);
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

        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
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

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = false;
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

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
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
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                        CodeGen();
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

        private void TxtSupCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_Enter_1(object sender, EventArgs e)
        {
            try
            {
                LblHelp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_Leave_1(object sender, EventArgs e)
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

        private void TxtSupCode_KeyDown_1(object sender, KeyEventArgs e)
        {
                //try
                //{
                //    if (e.KeyCode != Keys.Escape)
                //    {
                //        int keyCode = (int)Keys.F1;
                //        if ((int)e.KeyCode == keyCode)
                //        {
                //            Callsearch("Supplier");
                //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                //            FrmV.Show(this);
                //        }
                //        else
                //        {
                //            e.SuppressKeyPress = false;
                //            e.Handled = true;
                //        }
                //    }
                //    e.Handled = true;
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}
        }

        private void TxtSupCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

                //try
                //{
                //    if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                //    {
                //        Callsearch("Supplier");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                //        FrmV.Show(this);
                //        e.Handled = true;
                //    }
                //    e.Handled = true;
                //}
                //catch (Exception ex)
                //{
                //    MessageBox.Show(ex.Message.ToString());
                //}
        }

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            try
            {
                PnlGrnserial.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSecurityNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbPoType.Text != "")
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Please select the PO Type", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        private void GrdGrnSlMain_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdGrnSlMain.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("BatchLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                FrmV.Show(this);
            }
        }

        private void GrdGrnSlMain_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdGrnSlMain, 0, 13);
                }

                if (e.KeyCode == Keys.F1)
                {

                    if (GrdGrnSlMain.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BatchLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.Show(this);
                    }

                }


                if (GrdGrnSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }



                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdGrnSlMain);

                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdGrnSlMain.Rows.Insert(GrdGrnSlMain.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdGrnSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSlMain_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGrnSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSlMain_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdGrnSlMain);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSlMain_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdGrnSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdGrnSlMain_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdGrnSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSlMain_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            

            try
            {

                if (GrdGrnSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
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
                TxtGrnDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtGrnDate.Text = "";
                    MessageBox.Show("Grn Date Should be Within the Accounting Year");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void DT2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                txtSecurityDt.Text = Convert.ToDateTime(DT2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP4_ValueChanged_1(object sender, EventArgs e)
        {
                
            try
            {
                TxtDcDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
                if (TxtDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("DC  Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtDcDate.Text), "Grn Date") == false)
                    {
                        TxtDcDate.Text = "";
                        TxtDcDate.Focus();
                    }
                }
            }
            

            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                TxtBillDate.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
                if (Gateinward == "Yes")
                {
                    CmbPoType.Text = "With PO";
                    GrdSupGrn.Columns["LotNo"].Visible = true;
                }
                else if (Gateinward == "No")
                {
                    CmbPoType.Text = "WithOut PO";
                    GrdSupGrn.Columns["LotNo"].Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSlMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (GrdGrnSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdGrnSlMain_CellValidated_1(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdGrnSlMain.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSchedule_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            try
            {

                CalConvwgt();
                POTotalQty();
                
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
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


        private void POTotalQty()
        {
            string PONo;
            double dblTotal = 0, TotQty = 0.00,AdvQty=0,totAdvQty=0;
            double PndQty = 0, RecQty = 0, RecQty1=0;
            for (int i = 0; i < GridSchedule.Rows.Count; i++)
            {
                if (Convert.ToDouble(GridSchedule.Rows[i].Cells[10].Value) == 0.00)
                {
                    GridSchedule.Rows[i].Cells[12].Value = Convert.ToDouble(GridSchedule.Rows[i].Cells[4].Value) * Convert.ToDouble(GridSchedule.Rows[i].Cells[8].Value);
                }
                else
                {
                    GridSchedule.Rows[i].Cells[12].Value = Convert.ToDouble(GridSchedule.Rows[i].Cells[4].Value) * Convert.ToDouble(GridSchedule.Rows[i].Cells[10].Value);
                }
                if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[11].Value) == true)
                {
                    PONo = Convert.ToString(GridSchedule.Rows[i].Cells[2].Value);
                    string OpenPO = SW.SWGet_Name("ChkOpen", "Tbl_POSupplierHd", "PoNo", PONo);
                    PndQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[6].Value);
                    AdvQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[7].Value);
                    RecQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[8].Value);

                    RecQty1 = Convert.ToDouble(GridSchedule.Rows[i].Cells[10].Value);

                    if (AdvQty == 0 && Convert.ToInt16(GridSchedule.Rows[i].Cells[11].Value)==1)
                    {
                         GridSchedule.Rows[i].Cells[7].Value=RecQty.ToString();
                    }


                    string UOM = Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value);
                    string PurchaseUOM = Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value);
                    GateinwardApplicable = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "GateInwardApplicable", "NO");

                    if (GateinwardApplicable == "NO")
                    {


                        String Category = SW.SWGet_Name("category", "tbl_itemhd", "Itemcode", txtPoItemCode.Text);
                        if (Category == "Raw Material")
                        {
                            if (RecQty > PndQty)
                            {
                                string Per = SW.SWGet_Name("TolerancePer", "Tbl_StoresSettingScreen", "1", "1");
                                if (!string.IsNullOrEmpty(Per))
                                {
                                    double Value1 = RecQty;
                                    double Value2 = PndQty;
                                    double Diff = Value1 - Value2;
                                    if (Diff < 0)
                                    {
                                        Diff = -Diff;
                                    }
                                    double Avg = (Value1 + Value2) / 2;
                                    double Percentage = (Diff / Avg) * 100;
                                    if (Percentage > Convert.ToDouble(Per))
                                    {
                                        MessageBox.Show("The difference between standard conversion weight and actual onversion weight with allowed " + Per + " %");
                                        GridSchedule.Rows[i].Cells[8].Value = "0.0";
                                    }
                                }
                            }
                        }
                        else
                        {
                            if (UOM == PurchaseUOM)
                            {
                                if (OpenPO == "0")
                                {
                                    if ((Convert.ToString(GrdSupGrn.CurrentRow.Cells[6].Value) == Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value)))
                                    {
                                        if (RecQty > PndQty)
                                        {
                                            MessageBox.Show("Received Qty Should Not Be greater then Pending Qty", SW.strCompanyName);
                                            GridSchedule.Rows[i].Cells[8].Value = "0.0";
                                            return;
                                        }
                                    }
                                    //else if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value) != "")
                                    //{
                                    //    if (RecQty1 > PndQty)
                                    //    {
                                    //        MessageBox.Show("Conversion Qty Should Not Be greater then Pending Qty", SW.strCompanyName);
                                    //        GridSchedule.Rows[i].Cells[10].Value = "0.0";
                                    //        return;
                                    //    }
                                    //}
                                    else
                                    {
                                        if (RecQty > PndQty)
                                        {
                                            MessageBox.Show("Received Qty Should Not Be greater then Pending Qty", SW.strCompanyName);
                                            GridSchedule.Rows[i].Cells[8].Value = "0.0";
                                            return;
                                        }
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        if (UOM == PurchaseUOM)
                        {
                            if (OpenPO == "0")
                            {
                                if ((Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value) == Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value)))
                                {
                                    if (RecQty > PndQty)
                                    {
                                        MessageBox.Show("Received Qty Should Not Be greater then Pending Qty", SW.strCompanyName);
                                        GridSchedule.Rows[i].Cells[8].Value = "0.0";
                                        return;
                                    }
                                }
                                //else if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value) != "")
                                //{
                                //    if (RecQty1 > PndQty)
                                //    {
                                //        MessageBox.Show("Conversion Qty Should Not Be greater then Pending Qty", SW.strCompanyName);
                                //        GridSchedule.Rows[i].Cells[10].Value = "0.0";
                                //        return;
                                //    }
                                //}
                                else
                                {
                                    if (RecQty > PndQty)
                                    {
                                        MessageBox.Show("Received Qty Should Not Be greater then Pending Qty", SW.strCompanyName);
                                        GridSchedule.Rows[i].Cells[8].Value = "0.0";
                                        return;
                                    }
                                }
                            }
                        }
                    }
                    //else
                    //{
                    //    if (RecQty1 > RecQty)
                    //    {
                    //        MessageBox.Show("Conversion Qty Should Not Be greater then Received Qty", SW.strCompanyName);
                    //        GridSchedule.Rows[i].Cells[10].Value = "0.0";
                    //        return;
                    //    }
                    //}
                    dblTotal = Convert.ToDouble(GridSchedule.Rows[i].Cells[8].Value);
                    TotQty = TotQty + dblTotal;
                    totAdvQty = totAdvQty + AdvQty;
                }
            }

            txtTotalPoQty.Text = TotQty.ToString();
            txttotAdvqty.Text = totAdvQty.ToString();

            if (txtTotalPoQty.Text == "")
            {
                txtTotalPoQty.Text = "0.0";
            }

            if (txttotAdvqty.Text == "")
            {
                txttotAdvqty.Text = "0.0";
            }

        }

        private void GridSchedule_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                CalConvwgt();
                POTotalQty();

            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GridSchedule_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                if (Convert.ToDouble(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value) > 0 && Convert.ToBoolean (GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value) == true)
                {
                    GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value;
                }
                

                POTotalQty();
                CalConvwgt();

            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GridSchedule_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar == (int)Keys.Space && GridSchedule.CurrentCell.ColumnIndex >= 8)
                {



                    if (Convert.ToBoolean(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value) == true)
                    {
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value = false;
                    }
                    else
                    {
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value = true;
                    }


                    if (Convert.ToDouble(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value) == 0)
                    {

                        GridSchedule.EndEdit();
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value;
                    }
                }
                POTotalQty();
                CalConvwgt();
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void GridSchedule_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.RowIndex > 0)
                {
                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GridSchedule.Rows[e.RowIndex].Cells[10].Value);
                    if (SelectVal == 0)
                    {
                        GridSchedule.Rows[e.RowIndex].Cells[7].Value = "0.00";

                    }
                    else
                    {
                        if (Convert.ToDouble(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value) == 0 && Convert.ToDouble(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value) > 0)
                        {
                            GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[5].Value;
                        }
                    }


                    CalConvwgt();
                    POTotalQty();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void BtnSchCancel_Click(object sender, EventArgs e)
        {

            GridSchedule.Rows.Clear();
            PanelPoVsSchedule.Visible = false;
            PanelPoVsSchedule.SendToBack();

        }

        private void GrdSupGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                string ItemType = "";
                if (GrdSupGrn.CurrentCell.ColumnIndex == 5 || GrdSupGrn.CurrentCell.ColumnIndex == 11)
                {
                    CalculateTotal();
                }
                if (GrdSupGrn.CurrentCell.ColumnIndex == 11)
                {
                    if (GrdSupGrn.CurrentRow.Cells[5].Value != null && GrdSupGrn.CurrentRow.Cells[11].Value != null)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdSupGrn.CurrentRow.Cells[5].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdSupGrn.CurrentRow.Cells[11].Value)))
                        {
                            GrdSupGrn.CurrentRow.Cells[12].Value = Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[5].Value) * Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[11].Value);
                        }
                    }
                }
                if (GrdSupGrn.CurrentRow.Cells[0].Value != null)
                {
                    if (GrdSupGrn.CurrentRow.Cells[0].Value.ToString() != "")
                    {

                        if ((GrdSupGrn.CurrentCell.ColumnIndex == 5 && Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[5].Value) > 0))
                        {

                            if (CmbPoType.Text == "With PO")
                            {

                                PanelPoVsSchedule.Visible = true;
                                PanelPoVsSchedule.BringToFront();

                                txtPoItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                                txtPoItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[2].Value);
                                txtAdvisedQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);
                                txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[5].Value);
                                //DataTable DS = BL.SupGrnSelect("RMCheck", "", "", "", txtPoItemCode.Text, "", "", "");
                                //if (DS.Rows.Count > 0)
                                //{
                                //    Maincode = Convert.ToInt16(DS.Rows[0]["CountRM"].ToString());
                                //}
                                //Maincode = SW.SWGet_Name("MainGroup", "Tbl_ItemHd", "ItemCode", txtPoItemCode.Text);

                                if (BtnSubmit.Text == "&Submit" || StrAction == "Save")
                                {
                                    DisplayPoDetails(TxtSupCode.Text, txtPoItemCode.Text);
                                    CalConvwgt();
                                }
                                    

                                if (StrAction == "Update" && DtData2.Rows.Count > 0)
                                {

                                    FillScheduleGrid(DtData2, "DtData2");
                                    string MoveData;
                                    MoveData = SW.SWGetTblFld("GrnNo", "TBL_SUPPINSPHD", "GrnNo", Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text), "", "", "", "");
                                    if (string.IsNullOrEmpty(MoveData))
                                    {
                                        DisplayPoDetails1(TxtSupCode.Text, txtPoItemCode.Text);
                                    }
                                }

                                if (StrAction == "Update" && DtData7.Rows.Count > 0)
                                {

                                    //LotNoRequired();
                                    //LotQty();

                                    if (DtData7.Rows.Count >= 0)
                                    {
                                        FillLotGrid(DtData7, "DtData7");
                                    }
                                }


                                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[7].Value) == Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value))
                                {
                                    GridSchedule.Columns[11].ReadOnly = false;
                                }
                                else
                                {
                                    GridSchedule.Columns[11].ReadOnly = false;
                                }

                                if (Convert.ToString(GrdSupGrn.CurrentRow.Cells[8].Value)=="")
                                {
                                    GridSchedule.Columns[11].ReadOnly = false;
                                }
                            }

                            else if (CmbPoType.Text == "WithOut PO")
                            {
                                ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value), "", "", "", "");

                                if (ItemType == "Yes")
                                {
                                    PnlGrnserial.Visible = true;
                                    PnlGrnserial.BringToFront();

                                    TxtSlItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                                    TxtSlItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[2].Value);
                                    TxtSlQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[4].Value);
                                    GrdGrnSlMain.Rows.Clear();

                                    if (StrAction == "Update")
                                    {
                                        if (DtData3.Rows.Count > 0)
                                        {
                                            FillSerialNoGridMain(DtData3, "DtData3");
                                        }


                                        if (DtData4.Rows.Count > 0)
                                        {
                                            FillSerialNoGrid(DtData4, "DtData4");
                                        }
                                    }

                                }



                            }

                        }
                        //else
                        //{
                        //    DtData2.Rows.Clear();
                        //    DtData3.Rows.Clear();
                        //    DtData4.Rows.Clear();
                        //}

                    }
                }
                //LotNoRequired();
               
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString(), SW.strCompanyName);
            }
        }

        private void GridSchedule_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {

            try
            {
                if (e.ColumnIndex == 6)
                {

                    bool SelectVal = Convert.ToBoolean(GridSchedule.Rows[e.RowIndex].Cells[11].Value);
                    if (SelectVal == true && Convert.ToDouble(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value) ==0)
                    {
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value;
                    }

                     
                }
                     
                //GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[6].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value;
                POTotalQty();

            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSchedule_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            
        }


        private void ChkPndQty()
        {

            #region Old
            double Qty = 0.0;
            double PndQty = 0.0, DcQty = 0.0, OldQty = 0;

            for (int i = 0; i <= GrdSupGrn.Rows.Count - 1; i++)
            {


                if (Convert.ToString(GrdSupGrn.Rows[i].Cells[6].Value) == "")
                {
                    GrdSupGrn.Rows[i].Cells[6].Value = "0.0";

                }


                PndQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                DcQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value);
                Qty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value);
                //PPC = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[7].Value);
                string ItemCode = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);
                string UOM = Convert.ToString(GrdSupGrn.Rows[i].Cells[7].Value);
                string PurchaseUOM = Convert.ToString(GrdSupGrn.Rows[i].Cells[8].Value);
                GateinwardApplicable = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "GateInwardApplicable", "NO");

                if (GateinwardApplicable == "NO")
                {
                    String Category = SW.SWGet_Name("category", "tbl_itemhd", "Itemcode", ItemCode);
                    if (Category == "Raw Material")
                    {
                        if (Qty > PndQty)
                        {
                            string Per = SW.SWGet_Name("TolerancePer", "Tbl_StoresSettingScreen", "1", "1");
                            if (!string.IsNullOrEmpty(Per))
                            {
                                double Value1 = Qty;
                                double Value2 = PndQty;
                                double Diff = Value1 - Value2;
                                if (Diff < 0)
                                {
                                    Diff = -Diff;
                                }
                                double Avg = (Value1 + Value2) / 2;
                                double Percentage = (Diff / Avg) * 100;
                                if (Percentage > Convert.ToDouble(Per))
                                {
                                    MessageBox.Show("The difference between standard conversion weight and actual onversion weight with allowed " + Per + " %");
                                    GrdSupGrn.Rows[i].Cells[5].Value = "0.0";
                                }
                            }
                        }
                    }
                    else
                    {
                        if (UOM == PurchaseUOM)
                        {
                            GrdSupGrn.Rows[i].Cells[6].Value = Convert.ToDouble(DcQty - Qty);

                            //if (PPC > 0)
                            //{
                            //    NOC = Qty / PPC;
                            //    GrdSupGrn.Rows[i].Cells[8].Value = Math.Round(NOC, 2).ToString();
                            //}

                            //if (DcQty > 0 && CmbPoType.Text=="With PO")
                            //{
                            //    if (DcQty > PndQty)
                            //    {
                            //        MessageBox.Show("Available Pending Qty -->" + PndQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            //        GrdSupGrn.Rows[i].Cells[3].Value = "0.0";
                            //    }
                            //}


                            if (PndQty > 0)
                            {

                                if (Qty > DcQty)
                                {
                                    MessageBox.Show("Available Dc Qty -->" + PndQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    GrdSupGrn.Rows[i].Cells[5].Value = "0.0";
                                }
                            }
                        }
                        else
                        {
                            GrdSupGrn.Rows[i].Cells[6].Value = "0.00";
                        }
                    }

                }

                else
                {



                    if (UOM == PurchaseUOM)
                    {
                        GrdSupGrn.Rows[i].Cells[6].Value = Convert.ToDouble(DcQty - Qty);

                        //if (PPC > 0)
                        //{
                        //    NOC = Qty / PPC;
                        //    GrdSupGrn.Rows[i].Cells[8].Value = Math.Round(NOC, 2).ToString();
                        //}

                        //if (DcQty > 0 && CmbPoType.Text=="With PO")
                        //{
                        //    if (DcQty > PndQty)
                        //    {
                        //        MessageBox.Show("Available Pending Qty -->" + PndQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        //        GrdSupGrn.Rows[i].Cells[3].Value = "0.0";
                        //    }
                        //}


                        if (PndQty > 0)
                        {

                            if (Qty > DcQty)
                            {
                                MessageBox.Show("Available Dc Qty -->" + PndQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                GrdSupGrn.Rows[i].Cells[5].Value = "0.0";
                            }
                        }
                    }

                    else
                    {
                        GrdSupGrn.Rows[i].Cells[6].Value = "0.00";
                    }
                }
            }

            #endregion
            //if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value) > 0.00)
            //{
            //    double Qty = 0.0;
            //    double PndQty = 0.0,  AdQty= 0.0, OldQty = 0;
            //    for (int i = 0; i <= GrdSupGrn.Rows.Count - 1; i++)
            //    {
            //        PndQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value);
            //        AdQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value);
            //        if (PndQty < AdQty)
            //        {
            //            MessageBox.Show("Available InwardQty 
            //        }

            //    }

            //}

        }

        private void GrdSupGrn_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
              
        }

        private void GridSchedule_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (e.ColumnIndex == 8)
                {
                    if (e.RowIndex > 0)
                    {
                        int SelectVal = 0;
                        SelectVal = Convert.ToInt32(GridSchedule.Rows[e.RowIndex].Cells[11].Value);
                        if (SelectVal == 1 && Convert.ToDouble(GridSchedule.Rows[e.RowIndex].Cells[7].Value) == 0)
                        {
                            GridSchedule.Rows[e.RowIndex].Cells[7].Value = Convert.ToDouble(GridSchedule.Rows[e.RowIndex].Cells[8].Value);
                        }
                    }
                     
                }

                CalConvwgt();
                POTotalQty();
                if (e.ColumnIndex == 10)
                {
                    string Per = SW.SWGet_NameTwo("genextrafield", "genericparameters", "gendefiner", "RM Tolerance", "gencode", "1");
                    if (!string.IsNullOrEmpty(Per))
                    {
                        double Value1 = Convert.ToDouble(GridSchedule.Rows[e.RowIndex].Cells[9].Value);
                        double Value2 = Convert.ToDouble(GridSchedule.Rows[e.RowIndex].Cells[10].Value);
                        double Diff = Value1 - Value2;
                        if (Diff < 0)
                        {
                            Diff = -Diff;
                        }
                        double Avg = (Value1 + Value2) / 2;
                        double Percentage = (Diff / Avg) * 100;
                        if (Percentage > Convert.ToDouble(Per))
                        {
                            MessageBox.Show("The difference between standard conversion weight and actual onversion weight with allowed " + Per + " %");
                        }
                    }
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void DataTableClear()
        {
            DtData1.Rows.Clear();
            DtData2.Rows.Clear();
            DtData3.Rows.Clear();
            DtData4.Rows.Clear();
            DtData5.Rows.Clear();
            DtData7.Rows.Clear();
        
        }

        private void TxtDcNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDcNo.Text != "")
                {
                    Tmpvar();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtGrnDate_Validated(object sender, EventArgs e)
        {
            try
            {
                lbldate1.Visible = false;
                if (TxtGrnDate.Text.Length < 10)
                {
                    SW.IsDate(TxtGrnDate.Text);
                    TxtGrnDate.Clear();
                    TxtGrnDate.Focus();
                }
                else
                {
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGrnDate.Text = "";
                        MessageBox.Show("Grn Date Should be Within the Accounting Year");
                    }
                
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_Leave(object sender, EventArgs e)
        {
            try
            {
                 
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGrnDate.Text = "";
                        MessageBox.Show("Grn Date Should be Within the Accounting Year");
                    }

                 
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    Tmpvar1();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcDate_Leave_1(object sender, EventArgs e)
        {
            try
            {
                
                if (TxtDcDate.Text != "")
                {
                    if (TxtDcDate.TextLength < 10)
                    {
                        SW.IsDate(TxtDcDate.Text);
                        TxtDcDate.Clear();
                        TxtDcDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Dc Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtDcDate.Text), "Grn Date") == false)
                        {
                            TxtDcDate.Text = "";
                            TxtDcDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("DC  Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtDcDate.Text), "Grn Date") == false)
                    {
                        TxtDcDate.Text = "";
                        TxtDcDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Leave_1(object sender, EventArgs e)
        {
            try
            {

                if (TxtBillDate.Text != "")
                {
                    if (TxtBillDate.TextLength < 10)
                    {
                        SW.IsDate(TxtBillDate.Text);
                        TxtBillDate.Clear();
                        TxtBillDate.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChkGrt("Bill Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Grn Date") == false)
                        {
                            TxtBillDate.Text = "";
                            TxtBillDate.Focus();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtBillDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Bill  Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtBillDate.Text), "Grn Date") == false)
                    {
                        TxtDcDate.Text = "";
                        TxtDcDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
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
                        if (CmbPoType.Text != "")
                        {
                            Callsearch("GateInward");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                            FrmV.Show(this);
                        }
                        else
                        {
                            MessageBox.Show("Please select the PO Type", SW.strCompanyName);
                        }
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
                    if (CmbPoType.Text != "")
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Please select the PO Type", SW.strCompanyName);
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_KeyPress_1(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtBillDate);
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

        private void TxtDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //e.Handled = true;
        }

        private void TxtBillNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //e.Handled = true;
        }

        private void txtSecurityNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(LblS2, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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

        private void txtSecurityDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GridSchedule_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.ColumnIndex == 8)
                {
                    if (e.RowIndex > 0)
                    {
                        int SelectVal = 0;
                        if (Convert.ToBoolean(GridSchedule.Rows[e.RowIndex].Cells[11].Value) == true)
                        {
                            SelectVal = Convert.ToInt32(GridSchedule.Rows[e.RowIndex].Cells[11].Value);
                            if (SelectVal == 1 && Convert.ToDouble(GridSchedule.Rows[e.RowIndex].Cells[7].Value) == 0)
                            {
                                GridSchedule.Rows[e.RowIndex].Cells[7].Value = Convert.ToDouble(GridSchedule.Rows[e.RowIndex].Cells[8].Value);
                            }
                        }
                    }
                }
            CalConvwgt();
            POTotalQty();
        }

       

        private void GridSchedule_CellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 11)
            {
                GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value;
       
            }
        }

        private void GridSchedule_CellMouseUp(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.ColumnIndex == 11)
            {
                if (e.RowIndex > 0)
                {
                    if (Convert.ToBoolean(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value) == true)
                    {
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value = false;
                    }
                    else
                    {
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[11].Value = true;
                    }

                    int SelectVal = 0;
                    SelectVal = Convert.ToInt32(GridSchedule.Rows[e.RowIndex].Cells[11].Value);
                    if (SelectVal == 0)
                    {
                        GridSchedule.Rows[e.RowIndex].Cells[7].Value = "0.00";

                    }

                    else if (!string.IsNullOrEmpty(Convert.ToString(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value)) && Convert.ToDouble(GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value) == 0)
                    {
                        GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[7].Value = GridSchedule.Rows[GridSchedule.CurrentRow.Index].Cells[8].Value;
                    }

                }
                CalConvwgt();
            }
        }

        private void TxtSupName_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CalculateTotal()
        {

            Double  totrevqty;
            Double  RecQty;
            totrevqty = 0;
            Double value = 0, TotalValue = 0;


            for (int i = 0; i < GrdSupGrn.Rows.Count - 1; i++)
            {
                if (GrdSupGrn.Rows[i].Cells[5].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSupGrn.Rows[i].Cells[5].Value)))
                    {
                        RecQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value);
                        totrevqty = totrevqty + Convert.ToDouble(RecQty);
                    }
                }
                if (GrdSupGrn.Rows[i].Cells[5].Value != null && GrdSupGrn.Rows[i].Cells[11].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSupGrn.Rows[i].Cells[5].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdSupGrn.Rows[i].Cells[11].Value)))
                    {
                        value = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value) * Convert.ToDouble(GrdSupGrn.Rows[i].Cells[11].Value);
                        TotalValue = TotalValue + Convert.ToDouble(value);
                    }
                }

            }

                txtTotalQty.Text = Math.Round(totrevqty, 2).ToString();
                TxtGRNValue.Text = Math.Round(TotalValue).ToString();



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
                     dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate),"");
                     int count = dt.Rows.Count;
                     if (count != 0)
                     {
                         flag = false;
                         return false;
                     }
                     dt1 = BL.Autolock("CheckNonworkSat", dt2, Convert.ToString(testDate),"");
                     int count2 = dt1.Rows.Count;
                     if (count2 != 0)
                     {
                         flag = false;
                         return false;
                     }

                     break;
                 case DayOfWeek.Friday:
                     dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate),"");
                     int count1 = dt.Rows.Count;
                     if (count1 != 0)
                     {
                         flag = false;
                         return false;
                     }
                     break;
                 case DayOfWeek.Thursday:
                     dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate),"");
                     int count3 = dt.Rows.Count;
                     if (count3 != 0)
                     {
                         flag = false;
                         return false;
                     }
                     break;
                 case DayOfWeek.Wednesday:
                     dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate),"");
                     int count4 = dt.Rows.Count;
                     if (count4 != 0)
                     {
                         flag = false;
                         return false;
                     }
                     break;
                 case DayOfWeek.Tuesday:
                     dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate),"");
                     int count5 = dt.Rows.Count;
                     if (count5 != 0)
                     {
                         flag = false;
                         return false;
                     }
                     break;
                 case DayOfWeek.Monday:
                     dt = BL.Autolock("CheckHoliday", dt2, Convert.ToString(testDate),"");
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

                        
                         if ((Convert.ToDateTime((testDate).ToString("dd/MM/yyyy"))== Convert.ToDateTime((CurrentDate).ToString("dd/MM/yyyy"))))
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
              Dt = BL.Autolock("PendingGateinward", LockDt, MdlAuto.StrAccYear,Code);
              if (Dt.Rows.Count > 0)
              {
                  for (int i = 0; i < Dt.Rows.Count; i++)
                  {
                      if (Check(Dt.Rows[i]["InwardNo"].ToString()) == false)
                      {
                          DataTable dt1 = new DataTable();
                          DataTable FlagDt = new DataTable();
                          dt1 = BL.Autolock("SelectSupGrn", LockDt, "", Convert.ToString(Dt.Rows[i]["InwardNo"].ToString()));
                          string flag = SW.SWGet_NameTwo("flag", "tbl_pending", "TransNo", Dt.Rows[i]["InwardNo"].ToString(), "Type", "Supplier GRN");
                          if (flag == "1")
                          {
                              string RevisionDate = SW.SWGet_NameTwo("EntryDate", "tbl_pending", "TransNo", Dt.Rows[i]["InwardNo"].ToString(), "Type", "Supplier GRN");
                              DateTime RevDate = Convert.ToDateTime(RevisionDate);
                              if (RepeatedCheck(RevDate) == false)
                              {
                                  dt1 = BL.Autolock("UpdateSupGrn", LockDt, Dt.Rows[i]["InwardNo"].ToString(), "");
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

                  Dt = BL.Autolock("SupGrnInsert", DtAllocate6,Code, "");
                  DtData6.Rows.Clear();
                  DtAllocate6.Rows.Clear();
              }


        }

        private bool ChkInnerGridSuppQty(DataTable DataTab)
        {
            string ItemCode;
            Double Schqty = 0, SchDtQty = 0, RecQty = 0, RecDtQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdSupGrn.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value) > 0)
                    {
                        ItemCode = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);
                        Schqty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value);
                        RecQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        SchDtQty = 0;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + TxtGrnNo.Text +
                                "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ItemCode"].ToString() == ItemCode))
                            {
                                SchDtQty = SchDtQty + Convert.ToDouble(DataTab.Rows[inti]["AdvisedQty"].ToString());
                                RecDtQty = RecDtQty + Convert.ToDouble(DataTab.Rows[inti]["ReceivedQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (Math.Round(Schqty, 2) != Math.Round(SchDtQty, 2))
                        {
                            MessageBox.Show("Adviced Quantity and  Inner Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        if (Math.Round(RecQty, 2) != Math.Round(RecDtQty, 2))
                        {
                            MessageBox.Show("Received Quantity and  Inner Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }

                        SchDtQty = 0;
                        RecDtQty = 0;

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        End:
            return StrFlag;
        }


        private void InnerDataDelete(DataTable DT1,string ItemCode)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData2.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData2.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(ItemCode)))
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

        private void CmbPoType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                txtSecurityNo.Clear();
                txtSecurityDt.Clear();
                TxtSupCode.Clear();
                TxtSupName.Clear();
            }
            //if (CmbPoType.Text == "With PO")
            //{
            //    GrdSupGrn.Columns[3].ReadOnly = true;
            //}
            //else
            //{
            //    GrdSupGrn.Columns[3].ReadOnly = false;
            //}


           
        }

        private void filter()
        {
            TxtsLocationName.ForeColor = Color.Gray;
            TxtsLocationName.Text = "Press F1 For Choose";
            this.TxtsLocationName.Leave += new System.EventHandler(this.TxtsLocationName_Leave);
            this.TxtsLocationName.Enter += new System.EventHandler(this.TxtsLocationName_Enter);
            TxtSGrnNo.ForeColor = Color.Gray;
            TxtSGrnNo.Text = "Press F1 For Choose";
            this.TxtSGrnNo.Leave += new System.EventHandler(this.TxtSGrnNo_Leave);
            this.TxtSGrnNo.Enter += new System.EventHandler(this.TxtSGrnNo_Enter);
            TxtsSuppName.ForeColor = Color.Gray;
            TxtsSuppName.Text = "Press F1 For Choose";
            this.TxtsSuppName.Leave += new System.EventHandler(this.TxtsSuppName_Leave);
            this.TxtsSuppName.Enter += new System.EventHandler(this.TxtsSuppName_Enter);
            TxtsItemName.ForeColor = Color.Gray;
            TxtsItemName.Text = "Press F1 For Choose";
            this.TxtsItemName.Leave += new System.EventHandler(this.TxtsItemName_Leave);
            this.TxtsItemName.Enter += new System.EventHandler(this.TxtsItemName_Enter);
        }

        private void TxtsLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EditLocation(Supplier)");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsLocationName_Enter(object sender, EventArgs e)
        {
            if (TxtsLocationName.Text == "Press F1 For Choose")
            {
                TxtsLocationName.Text = "";
                TxtsLocationName.ForeColor = Color.Gray;
            }
        }

        private void TxtsLocationName_Leave(object sender, EventArgs e)
        {
            if (TxtsLocationName.Text.Length == 0)
            {
                TxtsLocationName.Text = "Press F1 For Choose";
                TxtsLocationName.ForeColor = Color.Gray;

            }
        }

        private void TxtsLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditLocation(Supplier)");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtsLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditLocation(Supplier)");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtsSuppName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EditSupplier(Supplier)");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsSuppName_Enter(object sender, EventArgs e)
        {
            if (TxtsSuppName.Text == "Press F1 For Choose")
            {
                TxtsSuppName.Text = "";
                TxtsSuppName.ForeColor = Color.Gray;
            }
        }

        private void TxtsSuppName_Leave(object sender, EventArgs e)
        {
            if (TxtsSuppName.Text.Length == 0)
            {
                TxtsSuppName.Text = "Press F1 For Choose";
                TxtsSuppName.ForeColor = Color.Gray;

            }
        }

        private void TxtsSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditSupplier(Supplier)");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtsSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditSupplier(Supplier)");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtsItemName_Enter(object sender, EventArgs e)
        {
            if (TxtsItemName.Text == "Press F1 For Choose")
            {
                TxtsItemName.Text = "";
                TxtsItemName.ForeColor = Color.Gray;
            }
        }

        private void TxtsItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EditItem(Supplier)");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtsItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EditItem(Supplier)");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtsItemName_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                Callsearch("EditItem(Supplier)");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtsItemName_Leave(object sender, EventArgs e)
        {
            if (TxtsItemName.Text.Length == 0)
            {
                TxtsItemName.Text = "Press F1 For Choose";
                TxtsItemName.ForeColor = Color.Gray;

            }
        }

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (DTP3.Text != "")
                {
                    TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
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

        private void Dtp6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                if (Dtp6.Text != "")
                {
                    TxtTo.Text = Convert.ToDateTime(Dtp6.Text).ToString("dd/MM/yyyy");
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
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

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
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

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            try
            {
               
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtFrom.Clear();
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "";
                                TxtFrom.Focus();
                            }
                        }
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

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtFrom);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        SW.SWDate(keyascii, TxtTo);
                        e.Handled = true;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Emt()
        {
            if (TxtSGrnNo.Text == "Press F1 For Choose")
            {
                TxtSGrnNo.Text = "";
            }
            if (TxtsItemName.Text == "Press F1 For Choose")
            {
                TxtsItemName.Text = "";
            }
            if (TxtsLocationName.Text == "Press F1 For Choose")
            {
                TxtsLocationName.Text = "";
            }
            if (TxtsSuppName.Text == "Press F1 For Choose")
            {
                TxtsSuppName.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSGrnNo.Text == "")
            {
                TxtSGrnNo.ForeColor = Color.Gray;
                TxtSGrnNo.Text = "Press F1 For Choose";
                this.TxtSGrnNo.Leave += new System.EventHandler(this.TxtSGrnNo_Leave);
                this.TxtSGrnNo.Enter += new System.EventHandler(this.TxtSGrnNo_Enter);
            }
            if (TxtsItemName.Text == "")
            {
                TxtsItemName.ForeColor = Color.Gray;
                TxtsItemName.Text = "Press F1 For Choose";
                this.TxtsItemName.Leave += new System.EventHandler(this.TxtsItemName_Leave);
                this.TxtsItemName.Enter += new System.EventHandler(this.TxtsItemName_Enter);
            }
            if (TxtsLocationName.Text == "")
            {
                TxtsLocationName.ForeColor = Color.Gray;
                TxtsLocationName.Text = "Press F1 For Choose";
                this.TxtsLocationName.Leave += new System.EventHandler(this.TxtsLocationName_Leave);
                this.TxtsLocationName.Enter += new System.EventHandler(this.TxtsLocationName_Enter);
            }
                if (TxtsSuppName.Text == "")
                {
                    TxtsSuppName.ForeColor = Color.Gray;
                    TxtsSuppName.Text = "Press F1 For Choose";
                    this.TxtsSuppName.Leave += new System.EventHandler(this.TxtsSuppName_Leave);
                    this.TxtsSuppName.Enter += new System.EventHandler(this.TxtsSuppName_Enter);
                }
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Emt();
            try
            {
               
                //GrdOperation.Rows.Clear();

                 DataTable DS = new DataTable();
                   DS = BL.SupGrnSelect("Process", TxtSGrnNo.Text, TxtslocationCode.Text, TxtsSuppCode.Text, TxtsItemCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear);
                   GrdOperation.DataSource = DS;
                    //int row = DS.Tables[0].Rows.Count;
                    //if (row > 0)
                    //{
                    //    for (int i = 0; i < row; i++)
                    //    {
                    //        GrdOperation.Rows.Add();
                    //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
                    //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                    //    }
                    //}
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
           
            sShow();
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {

                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text.Length == 10)
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            MessageBox.Show("From Date Should be Within the Accounting Year", SW.strCompanyName);
                            TxtFrom.Clear();
                        }
                    }
                }
            }
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            if (TxtFrom.Text != "")
            {
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length == 10)
                    {

                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                        }
                    }
                }
            }
        }


        private void digit()
        { 
         // if (TxtDiscountPer.Text == "") TxtDiscountPer.Text = "0.00";)
        }
        private void CheckMove()
        { 
           // string Move=SW.

        }
        private bool ChkInnerQtyLinq(string Itemcode, double LotQty, bool LotValue)
        {
            var Results = from row in DtData7.AsEnumerable()
                          where ((row.Field<string>("ItemCode") == Itemcode))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                /* var newSort = from row in DtData7.AsEnumerable()
                               where ((row.Field<string>("ItemCode") == Itemcode))
                               group row by new { ItemCode = row.Field<string>("ItemCode") } into grp
                               select new
                               {
                                   //PurchaseIndentNote = grp.Key.PurIndNo,
                                   ItemCode = grp.Key.ItemCode,
                                   Qty = grp.Sum(r => r.Field<double>("Qty"))
                               };
                               //select row;

                 DataTable dt = new DataTable();
                 //dt.Columns.Add("PurchaseIndentNote", typeof(string));
                 dt.Columns.Add("ItemCode", typeof(string));
                 dt.Columns.Add("Qty", typeof(double));

                 foreach (var item in newSort)
                 {
                     dt.Rows.Add(item.ItemCode, item.Qty);
                 }*/
                double sumObject;
                sumObject = Convert.ToDouble(Found.Compute("Sum(LotQty)", "ItemCode = '" + Itemcode + "'"));

                if (LotQty != sumObject)
                {
                    MessageBox.Show("Lot Qty is Mismatched in Item Code : " + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LotValue = false;
                    return false;
                }

            }
            else
            {
                MessageBox.Show("Lot is Missing For This Item Row :" + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                LotValue = false;
                return false;
            }
            //else
            //{
            //    int k = i + 1;
            //    MessageBox.Show("Schedule date and schedule qty should not be empty for Row No : " + k + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //    LotValue = false;
            //    return false;
            //}

            return LotValue;

        }

        private bool ChkInnerQty()
        {

            bool LotValue = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                //DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                for (int i = 0; i < GrdSupGrn.Rows.Count - 1; i++)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value));
                    if (a == "Yes")
                    {
                       /* DRow1 = DTMain.NewRow();
                        //DRow1["PurchaseIndentNote"] = Convert.ToString(GrdPOSupplier[i, 1]);
                        DRow1["ItemCode"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);
                        DRow1["ReceivedQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value);
                        DTMain.Rows.Add(DRow1);*/

                        if (ChkInnerQtyLinq(Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value), Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value), LotValue) == false)
                        {
                            return false;
                        }
                    }
                }

                /*if (DtData7.Rows.Count > 0)
                {
                    for (int i = 0; i < DTMain.Rows.Count; i++)
                    {
                        if (DTMain.Rows[i]["ItemCode"].ToString() != "" && DTMain.Rows[i]["ReceivedQty"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, LotValue) == false)
                            {
                                return false;
                            }

                        }
                        else if (DTMain.Rows[i]["ItemCode"].ToString() == "" && DTMain.Rows[i]["ReceivedQty"].ToString() != "")
                        {
                            if (ChkInnerQtyLinq(DTMain, i, LotValue) == false)
                            {
                                return false;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Schedule date and schedule qty should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LotValue = false;
                    return false;
                }*/
                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return LotValue;
        }


        private bool ChkQty()
        {

            bool RetValue = true;

            for (int i = 0; i < GrdSupGrn.Rows.Count; i++)
            {
                string UOM = Convert.ToString(GrdSupGrn.Rows[i].Cells[7].Value);
                string PurchaseUOM = Convert.ToString(GrdSupGrn.Rows[i].Cells[8].Value);
                if (UOM == PurchaseUOM)
                {
                    if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value) > 0)
                    {

                        if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value) != (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value) + Convert.ToDouble(GrdSupGrn.Rows[i].Cells[6].Value)))
                        {
                            MessageBox.Show("Total Qty Mismatched in Row" + i + 1, SW.strCompanyName);
                            RetValue = false;
                        }
                    }
                }

            }

            return RetValue;
         }

       

        private void FullShortage()
        {

            List<string> strshortage = new List<string>();
            for (int i = 0; i < GrdSupGrn.Rows.Count; i++)
            {

                if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[4].Value) > 0)
                {

                    if (Convert.ToString((GrdSupGrn.Rows[i].Cells[5].Value)) == "")
                    {
                        GrdSupGrn.Rows[i].Cells[5].Value = 0;
                    }
                    if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value) == (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value) + Convert.ToDouble(GrdSupGrn.Rows[i].Cells[6].Value)))
                    {
                        if (Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value) == 0)
                        {

                            strshortage.Add(Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value));
                        }
                       
                    }
                }

            }
            if (strshortage.Any())
            {
                if (strshortage.ToList().Count > 1)
                {
                    MessageBox.Show("Item(s) " + String.Join(", ", strshortage.ToArray()) + " are fully shortaged", SW.strCompanyName);
                }
                else
                {
                    MessageBox.Show("Item " + strshortage.ToArray()[0] + " is fully shortaged", SW.strCompanyName);
                }
            }
            //MessageBox.Show("Item " + GrdSupGrn.Rows[i].Cells[0].Value + " is fully shortage", SW.strCompanyName);

            
        }

        //private void CalConvwgt()
        //{
        //    for (int i = 0; i < GridSchedule.Rows.Count; i++)
        //    {
        //        if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[11].Value) == true)
        //        {                    
        //                if (Convert.ToString(GridSchedule.Rows[i].Cells[7].Value) != "")
        //                {
        //                    Double Weight = 0.00;
        //                    double RecvQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[7].Value);

        //                    //String RmWgt = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", txtPoItemCode.Text);
        //                    //if (RmWgt != "")
        //                    //{
        //                    //    Weight = RecvQty * (Convert.ToDouble(RmWgt));
        //                    //}
        //                    //else
        //                    //{
        //                    //    Weight = RecvQty * 0.00;
        //                    //}

        //                    String RmMtr = SW.SWGet_Name("WeightMtr", "Tbl_ItemHd", "ItemCode", txtPoItemCode.Text);
        //                    if (RmMtr != "")
        //                    {
        //                        Weight = RecvQty * (Convert.ToDouble(RmMtr));
        //                    }
        //                    else
        //                    {
        //                        Weight = RecvQty * 0.00;
        //                    }
        //                    GridSchedule.Rows[i].Cells[9].Value = Weight.ToString();
        //            //Double Weight = 0.00, Weightnew = 0.00;
        //            //double RecvQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[7].Value);
        //            //Weight = Convert.ToDouble(GridSchedule.Rows[i].Cells[9].Value);
        //            //Weightnew = RecvQty * Weight;
        //            //GridSchedule.Rows[i].Cells[10].Value = Weightnew.ToString();
        //                }
                   
        //        }
        //    }    

        //}
        private void CalConvwgt()
        {
            for (int i = 0; i < GridSchedule.Rows.Count; i++)
            {
                if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[11].Value) == true)
                {
                    if (Convert.ToString(GridSchedule.Rows[i].Cells[7].Value) != "")
                    {
                        Double Weight = 0.00;
                        double RecvQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[7].Value);
                        String RmWgt = SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", txtPoItemCode.Text);
                        if (RmWgt != "")
                        {
                            Weight = RecvQty * (Convert.ToDouble(RmWgt));
                        }
                        else
                        {
                            Weight = RecvQty * 0.00;
                        }
                        GridSchedule.Rows[i].Cells[9].Value = Weight.ToString();
                        //Double Weight = 0.00, Weightnew = 0.00;
                        //double RecvQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[7].Value);
                        //Weight = Convert.ToDouble(GridSchedule.Rows[i].Cells[9].Value);
                        //Weightnew = RecvQty * Weight;
                        //GridSchedule.Rows[i].Cells[10].Value = Weightnew.ToString();
                    }

                }
            }

        }
        private void GrpMain_Enter(object sender, EventArgs e)
        {

        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdSupGrn_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSupGrn.CurrentCell.ColumnIndex == 10)
            {
                LotNoRequired();
            }
            //LotQty();

        }

        private void GrdSupGrn_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            //LotNoRequired();
            //LotQty();
        }

        private void GrdSupGrn_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void btnLotCancel_Click(object sender, EventArgs e)
        {
            GrdLot.Rows.Clear();
            PnlLot.Visible = false;
            PnlLot.SendToBack();
        }

        private void PnlGrnPacking_Paint(object sender, PaintEventArgs e)
        {

        }

        private void btnLotOk_Click(object sender, EventArgs e)
        {
            string ItemType = "";
          
                if ((Convert.ToDouble(TxtLotQty.Text) != Convert.ToDouble(txtLottotal.Text)))
                {
                    MessageBox.Show("Advised Qty and Total Qty Not equal ", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    //GrdInnGRN.Rows.Clear();
                    return;
                }

                InnerDataDelLot(DtData7);
                ReadLotTable();
                PnlLot.Visible = false;

                //foreach (DataGridViewRow dgvrow in GrdSupGrn.Rows)
                //{
                //    GrdSupGrn.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
                //}
         
         }

        private void GrdLot_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void GrdLot_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void GrdLot_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void GrdSupGrn_MouseClick(object sender, MouseEventArgs e)
        {
            if (StrAction == "Update" && DtData7.Rows.Count > 0)
            {

                LotNoRequired();
                LotQty();

                if (DtData7.Rows.Count >= 0)
                {
                    FillLotGrid(DtData7, "DtData7");
                }
            }
        }

        private void GrdLot_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((int)e.KeyCode == (int)Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdLot, 0, 13);
                }
                else if ((int)e.KeyCode == (int)Keys.F2)
                {
                    SW.STRowDelete(GrdLot);
                }
                else if ((int)e.KeyCode == (int)Keys.F3)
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

        private void GrdLot_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdLot);
        }

        private void GrdLot_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdLot);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            ReadTool();
            Paneltool.Visible = false;
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Grdtool.Rows.Clear();
            Paneltool.Visible = false;
            Paneltool.SendToBack();
        }

        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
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

        private void TxtSupCode_KeyDown(object sender, KeyEventArgs e)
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
                            Callsearch("Supplier");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "GoodsReceipt(Supplier)");
                            FrmV.Show(this);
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
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void LoadReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                String com = TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text;
                RptOut = new ReportDocument();
                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                String reportPath = String.Format("{0}" + "Reports\\GRNSupplierTran.rpt", PathNew);
                RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                Tables tables = RptOut.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
                }
                RptOut.Refresh();
                RptOut.RecordSelectionFormula = ("({Tbl_SupGrnHd.GrnNo} = '") + com + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Supplier GRN", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {
                    
                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Supplier GRN";
                    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com + ".pdf"));
                
                    if (CC != "")
                    {
                        mail.CC.Add(CC);
                    }
                    SmtpServer.Port = 587;

                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;

            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }

        private void DtpEway_ValueChanged(object sender, EventArgs e)
        {
            TxtWayBillDate.Text = Convert.ToDateTime(DtpEway.Text).ToString("dd/MM/yyyy");
        }

        private void TxtWayBillDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtWayBillDate);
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

        private void TxtWayBillDate_Leave(object sender, EventArgs e)
        {

        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            //groupBox4.Visible = false;
        }

    }
}
