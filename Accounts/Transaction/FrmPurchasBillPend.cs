using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Drawing.Printing;
using System.Xml;
using System.IO;
using System.Collections;
using System.Diagnostics;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmPurchasBillPend : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        DataTable dt = new DataTable();
        DataSet DS = new DataSet();
        String RadType = "";
        string Location = "";
        DataSet DtJC = new DataSet();
        int Count = 0;
        DataTable Dt = new DataTable();
        public FrmPurchasBillPend()
        {
            InitializeComponent();
        }

        private void FrmPurchasBillPend_Load(object sender, EventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdPurchasBillPend);
            CmbBillType.Text = "Supplier";
            radbtnNormal.Checked = true;
            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
           //FillCategory();
            //if (TxtLocationCode.Text == "")
            //{
            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            //}
            Filllocation();
            ChkCat.Checked = true;
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                Location = "";
                GetLocation();
                switch (_strOpt)
                {
                        
                    case "Location":
                        SW.SWComSearch("select distinct a.LocationCode,a.LocationName from Tbl_Location a,UserLocation b where a.LocationCode=b.LocationCode and b.UserName='" + MdlAuto.StrUserName + "'", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SupplierName":
                        if (Location != "" && TxtItemCode.Text == "" && TxtGRNNo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SupplierName", "B.SupplierCode", "A.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtGRNNo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SupplierName", "B.SupplierCode", "A.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text == "" && TxtGRNNo.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and A.GrnNo ='" + TxtGRNNo.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SupplierName", "B.SupplierCode", "A.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtGRNNo.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and A.GrnNo ='" + TxtGRNNo.Text + "' and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SupplierName", "B.SupplierCode", "A.SupplierName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SubContractorName":
                        if (Location != "" && TxtItemCode.Text == "" && TxtGRNNo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ") and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractorName", "B.SupplierCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtGRNNo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ") and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractorName", "B.SupplierCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text == "" && TxtGRNNo.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ") and A.GrnNo ='" + TxtGRNNo.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractorName", "B.SupplierCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtGRNNo.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.SupplierCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ") and A.GrnNo ='" + TxtGRNNo.Text + "' and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SubContractorName", "B.SupplierCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "GRN":

                        if (Location != "" && TxtItemCode.Text == "" && TxtPartyCode.Text == "" && TXtSupCo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.GrnNo,A.GrnDate,A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "GRN", "A.GrnNo", "A.GrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SupplierCode", "Supplier Code", "A.SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtPartyCode.Text == "" && TXtSupCo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.GrnNo,A.GrnDate,A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "GRN", "A.GrnNo", "A.GrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SupplierCode", "Supplier Code", "A.SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text == "" && TxtPartyCode.Text != "" && TXtSupCo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.GrnNo,A.GrnDate,A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and A.SupplierCode ='" + TxtPartyCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "GRN", "A.GrnNo", "A.GrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SupplierCode", "Supplier Code", "A.SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtPartyCode.Text != "" && TXtSupCo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.GrnNo,A.GrnDate,A.SupplierCode,A.SupplierName FROM Tbl_SupGrnHd A,viwPndPurchaseBill B where A.GrnNo = B.GrnNo and A.LocationCode in(" + Location + ") and A.SupplierCode ='" + TxtPartyCode.Text + "' and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "GRN", "A.GrnNo", "A.GrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SupplierCode", "Supplier Code", "A.SupplierName", "Supplier Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SCGRN":

                        if (Location != "" && TxtItemCode.Text == "" && TxtPartyCode.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.SCGrnNo,A.SCGrnDate,A.SubContCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ") and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCGRN", "A.SCGrnNo", "A.SCGrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SubContCode", "SubContractor Code", "A.SubContName", "SubContractor Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtPartyCode.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.SCGrnNo,A.SCGrnDate,A.SubContCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ")  and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCGRN", "A.SCGrnNo", "A.SCGrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SubContCode", "SubContractor Code", "A.SubContName", "SubContractor Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text == "" && TxtPartyCode.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.SCGrnNo,A.SCGrnDate,A.SubContCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ")  and A.SubContCode ='" + TxtPartyCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCGRN", "A.SCGrnNo", "A.SCGrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SubContCode", "SubContractor Code", "A.SubContName", "SubContractor Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtItemCode.Text != "" && TxtPartyCode.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT A.SCGrnNo,A.SCGrnDate,A.SubContCode,A.SubContName FROM Tbl_SCGrnHd A,viwPndPurchaseBill B where A.SCGrnNo = B.GrnNo and A.SubContCode = B.SupplierCode and A.LocationCode in(" + Location + ")  and A.SubContCode ='" + TxtPartyCode.Text + "' and B.ItemCode ='" + TxtItemCode.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCGRN", "A.SCGrnNo", "A.SCGrnDate", this, "where", "GRN No", "GRN Date", "Asc", "A.SubContCode", "SubContractor Code", "A.SubContName", "SubContractor Name", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "Item":
                        if (Location != "" && TxtPartyCode.Text == "" && TxtGRNNo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.ItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SupGrnDt B,Tbl_ItemHd C,Tbl_SupGrnHd D where A.GrnNo = D.GrnNo and A.GrnNo = B.GrnNo and B.ItemCode = C.ItemCode and D.LocationCode in(" + Location + ")  and D.AccYear='" + MdlAuto.StrAccYear + "' and D.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtPartyCode.Text != "" && TxtGRNNo.Text == "")
                        {
                            //SW.SWComSearch("SELECT DISTINCT B.ItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SupGrnDt B,Tbl_ItemHd C,Tbl_SupGrnHd D where A.GrnNo = D.GrnNo and A.GrnNo = B.GrnNo and B.ItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and A.SupplierCode ='" + TxtPartyCode.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("SELECT DISTINCT B.ItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SupGrnDt B,Tbl_ItemHd C,Tbl_SupGrnHd D where A.GrnNo = D.GrnNo and A.GrnNo = B.GrnNo and B.ItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and A.SupplierCode ='" + TxtPartyCode.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and D.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtPartyCode.Text == "" && TxtGRNNo.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.ItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SupGrnDt B,Tbl_ItemHd C,Tbl_SupGrnHd D where A.GrnNo = D.GrnNo and A.GrnNo = B.GrnNo and B.ItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and A.GrnNo ='" + TxtGRNNo.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and D.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtPartyCode.Text != "" && TxtGRNNo.Text != "")
                        {
                            //SW.SWComSearch("SELECT DISTINCT B.ItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SupGrnDt B,Tbl_ItemHd C,Tbl_SupGrnHd D where A.GrnNo = D.GrnNo and A.GrnNo = B.GrnNo and B.ItemCode = C.ItemCode and D.LocationCode in(" + Location + ")  and A.SupplierCode ='" + TxtPartyCode.Text + "' and A.GrnNo ='" + TxtGRNNo.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and A.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("SELECT DISTINCT B.ItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SupGrnDt B,Tbl_ItemHd C,Tbl_SupGrnHd D where A.GrnNo = D.GrnNo and A.GrnNo = B.GrnNo and B.ItemCode = C.ItemCode and D.LocationCode in(" + Location + ")  and A.SupplierCode ='" + TxtPartyCode.Text + "' and A.GrnNo ='" + TxtGRNNo.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and D.GrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "Item", "B.ItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SCItem":
                        if (Location != "" && TxtPartyCode.Text == "" && TxtGRNNo.Text == "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.RetItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SCGrnDt B,Tbl_ItemHd C,Tbl_SCGrnHd D where A.GrnNo = D.SCGrnNo and A.GrnNo = B.SCGrnNo and B.RetItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and D.AccYear='" + MdlAuto.StrAccYear + "' and D.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCItem", "B.RetItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtPartyCode.Text != "" && TxtGRNNo.Text == "")
                        {
                            //SW.SWComSearch("SELECT DISTINCT B.RetItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SCGrnDt B,Tbl_ItemHd C,Tbl_SCGrnHd D where A.GrnNo = D.SCGrnNo and A.GrnNo = B.SCGrnNo and B.RetItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and A.SubContCode ='" + TxtPartyCode.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCItem", "B.RetItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("SELECT DISTINCT B.RetItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SCGrnDt B,Tbl_ItemHd C,Tbl_SCGrnHd D where A.GrnNo = D.SCGrnNo and A.GrnNo = B.SCGrnNo and B.RetItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and A.SupplierCode ='" + TxtPartyCode.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCItem", "B.RetItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtPartyCode.Text == "" && TxtGRNNo.Text != "")
                        {
                            SW.SWComSearch("SELECT DISTINCT B.RetItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SCGrnDt B,Tbl_ItemHd C,Tbl_SCGrnHd D where A.GrnNo = D.SCGrnNo and A.GrnNo = B.SCGrnNo and B.RetItemCode = C.ItemCode and D.LocationCode in(" + Location + ") and A.GrnNo ='" + TxtGRNNo.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and D.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCItem", "B.RetItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (Location != "" && TxtPartyCode.Text != "" && TxtGRNNo.Text != "")
                        {
                            //SW.SWComSearch("SELECT DISTINCT B.RetItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SCGrnDt B,Tbl_ItemHd C,Tbl_SCGrnHd D where A.GrnNo = D.SCGrnNo and A.GrnNo = B.SCGrnNo and B.RetItemCode = C.ItemCode and D.LocationCode in(" + Location + ")  and A.SubContCode ='" + TxtPartyCode.Text + "' and A.GrnNo ='" + TxtGRNNo.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCItem", "B.RetItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("SELECT DISTINCT B.RetItemCode,C.ItemName FROM viwPndPurchaseBill A,Tbl_SCGrnDt B,Tbl_ItemHd C,Tbl_SCGrnHd D where A.GrnNo = D.SCGrnNo and A.GrnNo = B.SCGrnNo and B.RetItemCode = C.ItemCode and D.LocationCode in(" + Location + ")  and A.SupplierCode ='" + TxtPartyCode.Text + "' and A.GrnNo ='" + TxtGRNNo.Text + "' and D.AccYear='" + MdlAuto.StrAccYear + "' and A.SCGrnDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SCItem", "B.RetItemCode", "C.ItemName", this, "where", "Item Code", "Item Name ", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        String year = SW.AccountYear().Substring(5, 4);
                        TxtFrom.Text = "01/04/" + (Convert.ToDouble(year) - 1).ToString();
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                         dt.Rows.Clear();
                         GrdPurchasBillPend.Rows = 4;
                        break;


                    case "GRN":
                        TxtGRNNo.Text = FrmView.listvar;
                        GrdPurchasBillPend.Rows = 4;
                        TxtPartyCode.Focus();
                        break;

                    case "SCGRN":
                        TxtGRNNo.Text = FrmView.listvar;
                        GrdPurchasBillPend.Rows = 4;
                        TxtPartyCode.Focus();
                        break;

                    case "Supplier":
                        TxtPartyCode.Text = FrmView.listvar;
                        TxtPartyName.Text = FrmView.ListSubVar;
                        GrdPurchasBillPend.Rows = 4;
                        TxtItemCode.Focus();
                        break;

                    case "SubContractor":
                        TxtPartyCode.Text = FrmView.listvar;
                        TxtPartyName.Text = FrmView.ListSubVar;
                        GrdPurchasBillPend.Rows = 4;
                        TxtItemCode.Focus();
                        break;


                    case "Item":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        GrdPurchasBillPend.Rows = 4;
                        BtnProcess.Focus();
                        break;

                    case "SCItem":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        GrdPurchasBillPend.Rows = 4;
                        BtnProcess.Focus();
                        break;

                    case "SupplierName":
                        TxtPartyCode.Text = FrmView.listvar;
                        TxtPartyName.Text = FrmView.ListSubVar;
                        GrdPurchasBillPend.Rows = 4;
                        TxtItemCode.Focus();
                        break;

                    case "SubContractorName":
                        TxtPartyCode.Text = FrmView.listvar;
                        TxtPartyName.Text = FrmView.ListSubVar;
                        GrdPurchasBillPend.Rows = 4;
                        TxtItemCode.Focus();
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmPurchasBillPend_FormClosing(object sender, FormClosingEventArgs e)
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
                e.Cancel = true;
                DialogResult MyAction = MessageBox.Show("Do you want to Exit?", SW.strCompanyName, MessageBoxButtons.YesNo);
                if (MyAction == DialogResult.Yes)
                {
                    BtnCancel_Click(1, e);
                    this.Hide();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPurchasBillPend_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog();

            sfd.Filter = "Excel (*.xls)|*.xls";

            if (sfd.ShowDialog() == DialogResult.OK)
            {
                GrdPurchasBillPend.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
                System.Diagnostics.Process.Start(sfd.FileName);
            }
        }  

        private void CmbPrint_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbPrint_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
       }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
            GrdPurchasBillPend.Rows = 4;
            GrdPurchasBillPend.Cols = 7;
            ChkAll.Checked = false;
            CmbBillType.Text = "Supplier"; TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            radbtnNormal.Checked = true;
            //FillCategory();
            //if (TxtLocationCode.Text == "")
            //{
            //    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
            //}
            ChkCat.Checked = false;
            Filllocation();
            ChkCat.Checked = true;
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            PrintDocument pd = GrdPurchasBillPend.PrintParameters.PrintDocument;
            pd.DefaultPageSettings.Landscape = true;
            Margins m = pd.DefaultPageSettings.Margins;
            m.Left = 25;
            m.Right = 25;
            m.Top = 25;
            m.Bottom = 25;
            GrdPurchasBillPend.PrintGrid("Subtotals",
                PrintGridFlags.ShowPreviewDialog |
                PrintGridFlags.ActualSize);
        }


        private void CmbJC_SelectedValueChanged(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(CmbJC.Text))
            {
                DtJC = BL.SelectPurchseBillPend(MdlAuto.StrAccYear, Convert.ToInt16(CmbJC.Text), TxtFrom.Text, TxtTo.Text, "Jc", TxtPartyCode.Text, TxtItemCode.Text, CmbPOType.Text, Dt, "");
                TxtFrom.Clear();
                TxtTo.Clear();
                if (DtJC.Tables[0].Rows.Count > 0)
                {
                    TxtFrom.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["FromDate"]).ToString("dd/MM/yyyy");
                    TxtTo.Text = Convert.ToDateTime(DtJC.Tables[0].Rows[0]["ToDate"]).ToString("dd/MM/yyyy");
                }
                //dt = BL.SelectJCPurRegister("", Convert.ToInt16(CmbJC.Text), RadType);
                DtJC = BL.SelectPurchseBillPend(TxtLocationCode.Text, Convert.ToInt16(CmbJC.Text), TxtFrom.Text, TxtTo.Text, CmbBillType.Text, TxtPartyCode.Text, TxtItemCode.Text, CmbPOType.Text, Dt, "");
                //FillCategory();
            }
        }

        private void radbtnCategory_CheckedChanged(object sender, EventArgs e)
        {
            SelectType();
        }

        private void radbtnState_CheckedChanged(object sender, EventArgs e)
        {
            SelectType();
        }

        private void SelectType()
        {
            if (radbtnJC.Checked == true)
            {
                CmbJC.Enabled = true;
                CmbJC.Text = "1";
                radbtnNormal.Checked = false;
                TxtFrom.Enabled = false;
                TxtTo.Enabled = false;
                DTP1.Enabled = false;
                DTP2.Enabled = false;
            }
            else if (radbtnNormal.Checked == true)
            {
                CmbJC.SelectedIndex = -1;
                TxtFrom.Clear();
                TxtTo.Clear();
                TxtFrom.Enabled = true;
                TxtTo.Enabled = true;
                DTP1.Enabled = true;
                DTP2.Enabled = true;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CmbJC.Enabled = false;
                radbtnJC.Checked = false;
            }

            //FillCategory();
        }

        private void FillCategory()
        {
            DataTable DtLocation = new DataTable();
            DataRow DRows = null;
            DataTable dt1 = new DataTable();
            DtLocation = new DataTable();
            DtLocation.Columns.Add(new DataColumn("LocationCode", typeof(String)));
            DtLocation.Columns.Add(new DataColumn("LocationName", typeof(String)));
            for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
            {
                if (ChkListMainGroup.GetItemChecked(i))
                {
                    string str = (string)ChkListMainGroup.Items[i];
                    string sp = str;
                    string[] sps;
                    sps = sp.Split("|".ToCharArray());
                    string Locationcode = sps[0];
                    DRows = DtLocation.NewRow();
                    DRows["LocationCode"] = Locationcode;
                    DtLocation.Rows.Add(DRows);
                    dt1 = DtLocation;
                }
                else
                {
                    string str = (string)ChkListMainGroup.Items[i];
                }
            }


            if (dt1.Rows.Count == 0)
            {
                MessageBox.Show("Should Be Must Any One Location ", SW.strCompanyName);
                return;
            }

            GrdPurchasBillPend.Rows = 4;
            if (CmbJC.Text == "") CmbJC.Text = "0";
            if (radbtnJC.Checked == true)
            {
                DtJC = BL.SelectPurchseBillPend(TxtLocationCode.Text, 0, TxtFrom.Text, TxtTo.Text, CmbBillType.Text, TxtGRNNo.Text, TxtItemCode.Text, CmbPOType.Text, dt1, TxtPartyCode.Text);
            }
            else if (radbtnNormal.Checked == true)
            {
                DtJC = BL.SelectPurchseBillPend(TxtLocationCode.Text, 0, TxtFrom.Text, TxtTo.Text, CmbBillType.Text, TxtGRNNo.Text, TxtItemCode.Text, CmbPOType.Text, dt1, TxtPartyCode.Text);
            }
            
            GrdPurchasBillPend.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPurchasBillPend.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            //GrdPurchasBillPend.Tree.Style = TreeStyleFlags.CompleteLeaf;
            //GrdPurchasBillPend.Tree.Column = 0;

            //set merging, dragging and freezing permissions
            GrdPurchasBillPend.AllowMerging = AllowMergingEnum.RestrictCols;
            GrdPurchasBillPend.AllowDragging = AllowDraggingEnum.Both;
            GrdPurchasBillPend.AllowFreezing = AllowFreezingEnum.Both;

            if (DtJC.Tables[0].Rows.Count > 0)
            {
                GrdPurchasBillPend.Rows = 4;
                GrdPurchasBillPend.Cols = 10;

                GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdPurchasBillPend.Cols - 1, SW.strCompanyName.ToUpper());
                if (CmbBillType.Text == "Supplier")
                {
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdPurchasBillPend.Cols - 1, "PURCHASE BILLS PENDING FOR ACCOUNTING");

                    GrdPurchasBillPend[3, 0] = "Supplier Name";
                    GrdPurchasBillPend[3, 1] = "GRN No";
                    GrdPurchasBillPend[3, 2] = "GRN Date";
                    GrdPurchasBillPend[3, 3] = "Dc/Bill No";
                    GrdPurchasBillPend[3, 4] = "Dc/Bill Date";
                    GrdPurchasBillPend[3, 5] = "ItemCode";
                    GrdPurchasBillPend[3, 6] = "Name of Item";
                    GrdPurchasBillPend[3, 7] = "Received Qty";
                    GrdPurchasBillPend[3, 8] = "PO Rate";
                    GrdPurchasBillPend[3, 9] = "Total Value";
                    //GrdPurchasBillPend[3, 10] = "Status";
                }
                else if (CmbBillType.Text == "SubContractor")
                {
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdPurchasBillPend.Cols - 1, "PURCHASE BILLS PENDING FOR ACCOUNTING");

                    GrdPurchasBillPend[3, 0] = "SubContractor Name";
                    GrdPurchasBillPend[3, 1] = "GRN No";
                    GrdPurchasBillPend[3, 2] = "GRN Date";
                    GrdPurchasBillPend[3, 3] = "Dc/Bill No";
                    GrdPurchasBillPend[3, 4] = "Dc/Bill Date";
                    GrdPurchasBillPend[3, 5] = "ItemCode";
                    GrdPurchasBillPend[3, 6] = "Name of Item";
                    GrdPurchasBillPend[3, 7] = "Received Qty";
                    GrdPurchasBillPend[3, 8] = "PO Rate";
                    GrdPurchasBillPend[3, 9] = "Total Value";
                    //GrdPurchasBillPend[3, 10] = "Status";
                }
                else
                {
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdPurchasBillPend.Cols - 1, "PURCHASE BILLS PENDING FOR ACCOUNTING");

                    GrdPurchasBillPend[3, 0] = "Supplier/SubContractor Name";
                    GrdPurchasBillPend[3, 1] = "GRN No";
                    GrdPurchasBillPend[3, 2] = "GRN Date";
                    GrdPurchasBillPend[3, 3] = "Dc/Bill No";
                    GrdPurchasBillPend[3, 4] = "Dc/Bill Date";
                    GrdPurchasBillPend[3, 5] = "ItemCode";
                    GrdPurchasBillPend[3, 6] = "Name of Item";
                    GrdPurchasBillPend[3, 7] = "Received Qty";
                    GrdPurchasBillPend[3, 8] = "PO Rate";
                    GrdPurchasBillPend[3, 9] = "Total Value";
                    //GrdPurchasBillPend[3, 10] = "Status";
                }
                if (radbtnJC.Checked == true)
                {
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, GrdPurchasBillPend.Cols - 1, "Period From  '" + Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy") + "' To '" + Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy") + "'");
                }
                else if (radbtnNormal.Checked == true)
                {
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, GrdPurchasBillPend.Cols - 1, "Period From  '" + Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy") + "' To '" + Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy") + "'");
                }
                GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 3, GrdPurchasBillPend.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, 0, 0, 3, GrdPurchasBillPend.Cols - 1, true);
                GrdPurchasBillPend.set_MergeRow(0, true);
                GrdPurchasBillPend.set_MergeRow(1, true);
                GrdPurchasBillPend.set_MergeRow(2, true);
                GrdPurchasBillPend.set_MergeRow(3, true);

                //for (int k = 0; k < GrdPurchasBillPend.Cols; k++) GrdPurchasBillPend[0, k] = "PURCHASE REGISTER - JC NO : '" + CmbJC.Text + "'";

                for (int i = 0; i < DtJC.Tables[0].Rows.Count; i++)
                {
                    GrdPurchasBillPend.Rows = GrdPurchasBillPend.Rows + 1;
                    //GrdPurchasBillPend.set_IsSubtotal(GrdPurchasBillPend.Rows - 1, true);
                    //GrdPurchasBillPend.set_RowOutlineLevel(GrdPurchasBillPend.Rows - 1, 0);
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 0] = DtJC.Tables[0].Rows[i]["SupplierName"].ToString();
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 1] = DtJC.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 2] = Convert.ToDateTime(DtJC.Tables[0].Rows[i]["GrnDate"]).ToString("dd/MM/yyyy");

                    if (DtJC.Tables[0].Rows[i]["DcNo"].ToString() == "")
                    {
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 3] = DtJC.Tables[0].Rows[i]["BillNo"].ToString();
                        if ((DtJC.Tables[0].Rows[i]["BillDate"]).ToString() == "")
                        {
                            GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 4] = "";
                        }
                        else
                        {
                            GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 4] = Convert.ToDateTime(DtJC.Tables[0].Rows[i]["BillDate"]).ToString("dd/MM/yyyy");
                        }
                    }
                    else
                    {
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 3] = DtJC.Tables[0].Rows[i]["DcNo"].ToString();
                        if ((DtJC.Tables[0].Rows[i]["DcDate"]).ToString() == "")
                        {
                            GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 4] = "";
                        }
                        else
                        {
                            GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 4] = Convert.ToDateTime(DtJC.Tables[0].Rows[i]["DcDate"]).ToString("dd/MM/yyyy");
                        }
                    }

                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 5] = DtJC.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 6] = (DtJC.Tables[0].Rows[i]["ItemName"]).ToString();
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 7] = (DtJC.Tables[0].Rows[i]["ReceivedQty"]).ToString();
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 8] = DtJC.Tables[0].Rows[i]["Rate"].ToString();
                    GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 9] = DtJC.Tables[0].Rows[i]["Value"].ToString();
                  
                   /* String SS = SW.SWGet_Name("GrnNo", "ViwQAPending", "GRNno", DtJC.Tables[0].Rows[i]["GrnNo"].ToString());
                    if (SS != "")
                    {
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 10] = "QA Pending";
                    }
                    else
                    {
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 10] = "";
                    }*/
                }
                //GrdPurchasBillPend.set_ColHidden(9, true);
                GrdPurchasBillPend.set_ColFormat(7, "N2");
                GrdPurchasBillPend.set_ColFormat(8, "N2");
                GrdPurchasBillPend.set_ColFormat(9, "N2");
                //GrdPurchasBillPend.Subtotal(AggregateEnum.Clear);
                GrdPurchasBillPend.Subtotal(AggregateEnum.Sum, 2, -1, 7);
                GrdPurchasBillPend.Subtotal(AggregateEnum.Sum, 2, -1, 8);
                GrdPurchasBillPend.Subtotal(AggregateEnum.Sum, 2, -1, 9);
                GrdPurchasBillPend.SubtotalPosition = SubtotalPositionEnum.BelowData;
                GrdPurchasBillPend.AutoSizeCols();
                //int licolwidth = 0;
                //for (int i = 0; i < GrdPurchasBillPend.Cols; i++)
                //{
                //    if (i != 3)
                //    {
                //        licolwidth = licolwidth + GrdPurchasBillPend.get_ColWidth(i);
                //    }
                //}
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            SW.SWCntrlsClear(this);
            dt.Rows.Clear();
            GrdPurchasBillPend.Rows = 2;
            CmbJC.SelectedIndex = -1;
            radbtnNormal.Checked = false;
            radbtnJC.Checked = false;
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //if (TxtFrom.Text != "" && TxtTo.Text != "")
            //{
            //    if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
            //    {
            //        TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //    }
            //    //FillCategory();
            //}
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
            //{
            //    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
            //}
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void DTP1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                        {
                            TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                            TxtFrom.Focus();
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //if (TxtFrom.Text != "" && TxtTo.Text != "")
                //{
                //    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                //    {
                //        TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                //    }
                //    //FillCategory();
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
            //{
            //    TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            //}
        }

        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy")) == false)
                {
                    TxtTo.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                }
                TxtTo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            TxtTo.Focus();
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
           
           
                if (!string.IsNullOrEmpty(CmbBillType.Text))
                {
                    this.Cursor = Cursors.WaitCursor;
                    FillCategory();
                    this.Cursor = Cursors.Default;
                }
                else
                {
                    MessageBox.Show("Please Select Bill Type", SW.strCompanyName);
                }
           
            
        }

        private void CmbBillType_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbBillType.Text == "Supplier")
                {
                    label3.Visible = true;
                    TxtGRNNo.Visible = true;
                    label5.Visible = true;
                    TxtItemName.Visible = true;
                    //CmbPOType.SelectedIndex = 1;
                    CmbPOType.Enabled = true;
                    SW.SWCntrlsClear(this);
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
                else if (CmbBillType.Text == "Both")
                {
                    label3.Visible = false;
                    TxtGRNNo.Visible = false;
                    label5.Visible = false;
                    TxtItemName.Visible = false;
                    CmbPOType.SelectedIndex = -1;
                    CmbPOType.Enabled = false;
                    SW.SWCntrlsClear(this);
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
                else
                {
                    label3.Visible = true;
                    TxtGRNNo.Visible = true;
                    label5.Visible = true;
                    TxtItemName.Visible = true;
                    CmbPOType.SelectedIndex = -1;
                    CmbPOType.Enabled = false;
                    SW.SWCntrlsClear(this);
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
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

        private void TxtPartyName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Location = "";
                GetLocation();
                if (Location != "")
                {
                    if (CmbBillType.Text == "Supplier")
                    {
                        Callsearch("SupplierName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SubContractorName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("PLease select the Location", SW.strCompanyName);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartyName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                Location = "";
                GetLocation();
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (Location != "")
                        {
                            if (CmbBillType.Text == "Supplier")
                            {
                                Callsearch("SupplierName");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                                FrmV.Show(this);
                            }
                            else
                            {
                                Callsearch("SubContractorName");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("PLease select the Location", SW.strCompanyName);
                            return;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Location = "";
                GetLocation();

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (Location != "")
                    {

                        if (CmbBillType.Text == "Supplier")
                        {
                            Callsearch("SupplierName");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SubContractorName");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("PLease select the Location", SW.strCompanyName);
                        return;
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

        private void TxtGRNNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Location = "";
                GetLocation();
                if (Location != "")
                {
                    if (CmbBillType.Text == "Supplier")
                    {
                        Callsearch("GRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SCGRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("PLease select the Location",SW.strCompanyName);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGRNNo_Enter(object sender, EventArgs e)
        {

        }

        private void TxtGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                 Location = "";
                GetLocation();
              
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (Location != "")
                        {
                            if (CmbBillType.Text == "Supplier")
                            {
                                Callsearch("GRN");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                                FrmV.Show(this);
                            }
                            else
                            {
                                Callsearch("SCGRN");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("PLease select the Location", SW.strCompanyName);
                            return;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                Location = "";
                GetLocation();
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (Location != "")
                    {

                        if (CmbBillType.Text == "Supplier")
                        {
                            Callsearch("GRN");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SCGRN");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("PLease select the Location", SW.strCompanyName);
                        return;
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

        private void TxtItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Location = "";
                GetLocation();
                if (Location != "")
                {
                    if (CmbBillType.Text == "Supplier")
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SCItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("Select LocationCode", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Location = "";
                    GetLocation();
                    if (Location != "")
                    {
                        if (CmbBillType.Text == "Supplier")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SCItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Location = "";
                    GetLocation();
                    if (Location != "")
                    {
                        if (CmbBillType.Text == "Supplier")
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SCItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        e.Handled = true;
                    }
                    else
                    {
                        MessageBox.Show("Select LocationCode", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                FrmV.Show(this);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                    FrmV.Show(this);
                    e.Handled = true;
                }

            }
            catch (Exception ex)
            {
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
                        if (TxtFrom.Text != "")
                        {

                            if (SW.SWValidateDate(Convert.ToDateTime(TxtFrom.Text).ToString("MM/dd/yyyy")) == false)
                            {
                                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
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

        private void GrdPurchasBillPend_KeyDown(object sender, KeyEventArgs e)
        {

            /*if (e.KeyCode == Keys.Enter)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdPurchasBillPend[Convert.ToInt16(GrdPurchasBillPend.Row.ToString()), 0])))
                {
                    if (Count == 0)
                    {
                        Count++;
                        FillCountBasedData();
                    }
                }
            }
            else if (e.KeyCode == Keys.Escape)
            {

                if (!string.IsNullOrEmpty(Convert.ToString(GrdPurchasBillPend[Convert.ToInt16(GrdPurchasBillPend.Row.ToString()), 0])))
                {
                    if (Count > 0)
                    {
                        Count--;
                        FillCountBasedData();
                    }
                    if (Count == 0)
                    {
                        FillCategory();
                    }
                }
            }*/
        }

        private void FillCountBasedData()
        {
            if (Count == 1)
            {

                DtJC = BL.SelectPurchseBillPend(TxtLocationCode.Text, 0, TxtFrom.Text, TxtTo.Text, "Enter", Convert.ToString(GrdPurchasBillPend[Convert.ToInt16(GrdPurchasBillPend.Row.ToString()), 1]), Convert.ToString(GrdPurchasBillPend[Convert.ToInt16(GrdPurchasBillPend.Row.ToString()), 7]), CmbPOType.Text, Dt, "");

                GrdPurchasBillPend.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
                GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GrdPurchasBillPend.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
                //GrdPurchasBillPend.Tree.Style = TreeStyleFlags.CompleteLeaf;
                //GrdPurchasBillPend.Tree.Column = 0;

                //set merging, dragging and freezing permissions
                GrdPurchasBillPend.AllowMerging = AllowMergingEnum.RestrictCols;
                GrdPurchasBillPend.AllowDragging = AllowDraggingEnum.Both;
                GrdPurchasBillPend.AllowFreezing = AllowFreezingEnum.Both;

                if (DtJC.Tables[0].Rows.Count > 0)
                {

                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 0, 0, 0, GrdPurchasBillPend.Cols - 1, SW.strCompanyName.ToUpper());
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 1, 0, 1, GrdPurchasBillPend.Cols - 1, "GRN No -'" + Convert.ToString(GrdPurchasBillPend[Convert.ToInt16(GrdPurchasBillPend.Row.ToString()), 1]) + "'");
                    GrdPurchasBillPend.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpText, 2, 0, 2, GrdPurchasBillPend.Cols - 1, "Period From  '" + Convert.ToDateTime(TxtFrom.Text).ToString("dd/MM/yyyy") + "' To '" + Convert.ToDateTime(TxtTo.Text).ToString("dd/MM/yyyy") + "'");

                    GrdPurchasBillPend.Rows = 4;
                    GrdPurchasBillPend.Cols = 4;
                    GrdPurchasBillPend[3, 0] = "PO No";
                    GrdPurchasBillPend[3, 1] = "Received Qty";
                    GrdPurchasBillPend[3, 2] = "Uom";
                    GrdPurchasBillPend[3, 3] = "PO Rate";


                    for (int i = 0; i < DtJC.Tables[0].Rows.Count; i++)
                    {
                        GrdPurchasBillPend.Rows = GrdPurchasBillPend.Rows + 1;
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 0] = DtJC.Tables[0].Rows[i]["PoNo"].ToString();
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 1] = DtJC.Tables[0].Rows[i]["ReceivedQty"].ToString();
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 2] = DtJC.Tables[0].Rows[i]["Uom"].ToString();
                        GrdPurchasBillPend[GrdPurchasBillPend.Rows - 1, 3] = DtJC.Tables[0].Rows[i]["Rate"].ToString();
                    }

                    GrdPurchasBillPend.set_ColFormat(1, "N2");
                    GrdPurchasBillPend.set_ColFormat(3, "N2");

                    int licolwidth = 0;
                    for (int i = 0; i < GrdPurchasBillPend.Cols; i++)
                    {
                        if (i != 3)
                        {
                            licolwidth = licolwidth + GrdPurchasBillPend.get_ColWidth(i);
                        }
                    }
                }


                //GrdPurchasBillPend.set_ColWidth(3, (GrdPurchasBillPend.Width - licolwidth) - 25);

                //for (int i = 1; i < GrdPurchasBillPend.Rows - 1; i++)
                //{
                //    if (GrdPurchasBillPend.get_IsSubtotal(i) != true)
                //    {
                //        GrdPurchasBillPend.set_IsCollapsed(i, true);
                //    }
                //}
            }
        }
        private void Filllocation()
        {
            DataSet dtLoc = new DataSet();
            dtLoc = BL.SelectPurchseBillPend(MdlAuto.StrUserName, 0, TxtFrom.Text, TxtTo.Text, "GetAllLocation", "", "", CmbPOType.Text, Dt, "");
            if (dtLoc.Tables[0].Rows.Count > 0)
            {
                ChkListMainGroup.Items.Clear();
                for (int i = 0; i < dtLoc.Tables[0].Rows.Count; i++)
                {
                    ChkListMainGroup.Items.Add(dtLoc.Tables[0].Rows[i]["LocationCode"].ToString() +" | " +  dtLoc.Tables[0].Rows[i]["LocationName"].ToString());
                }
            }
        }
        private void GetLocation()
        {
            DataTable Data = new DataTable();
            int Count = 0;
            string str = "";
            for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
            {
                if (ChkListMainGroup.GetItemChecked(i))
                {
                    Count = Count + 1;
                    string LocationName = (string)ChkListMainGroup.Items[i];
                    string sp = LocationName;
                    string[] sps;
                    sps = sp.Split("|".ToCharArray());
                    string LocationCode = sps[0];
                    //string LocationCode = SW.SWGet_Name("Locationcode", "Tbl_location", "LocationName", LocationName);
                    str = str + "," + "'" + (string)LocationCode + "'";
                    //str = str + ","+ (string)ChkListMainGroup.Items[i];
                }

            }

            if (str != "")
            {
                Location = str.Substring(1);
            }

        }
        private void ChkCat_CheckedChanged(object sender, EventArgs e)
        {

            if (ChkCat.Checked == true)
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, true);
                }
            }
            else
            {
                for (int i = 0; i < ChkListMainGroup.Items.Count; i++)
                {
                    ChkListMainGroup.SetItemChecked(i, false);
                }
            }
        }

        private void TxtSuppName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                 
                if (Location != "")
                {
                    if (CmbBillType.Text == "Supplier")
                    {
                        Callsearch("SupplierName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("SubContractorName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    MessageBox.Show("PLease select the Location", SW.strCompanyName);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                

                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (Location != "")
                        {
                            if (CmbBillType.Text == "Supplier")
                            {
                                Callsearch("SupplierName");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                                FrmV.Show(this);
                            }
                            else
                            {
                                Callsearch("SubContractorName");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("PLease select the Location", SW.strCompanyName);
                            return;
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSuppName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                 
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (Location != "")
                    {

                        if (CmbBillType.Text == "Supplier")
                        {
                            Callsearch("SupplierName");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("SubContractorName");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "PurchaseBillPend");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        MessageBox.Show("PLease select the Location", SW.strCompanyName);
                        return;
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

    }
}
