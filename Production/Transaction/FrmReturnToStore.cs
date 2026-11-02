using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;


namespace SWOT_MFG
{
    public partial class FrmReturnToStore : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataRow DRowSl;

        public FrmReturnToStore()
        {
            InitializeComponent();
        }

        private void FrmReturnToStore_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                
                SW.SWGridColor(GrdRetToStore);
                SW.SWRowHeaderNo(GrdRetToStore);

                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);

                SW.SWGridColor(GrdSerialNo);
                SW.SWRowHeaderNo(GrdSerialNo);
                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}


                DtData2 = new DataTable();
                DtData2.Columns.Add("EntryNo", typeof(String));
                DtData2.Columns.Add("InspNo", typeof(String));
                DtData2.Columns.Add("JobCardNo", typeof(String));
                DtData2.Columns.Add("MfgLocation", typeof(String));
                DtData2.Columns.Add("BatchNo", typeof(String));
                DtData2.Columns.Add("SerialNo", typeof(String));
                DtData2.Columns.Add("BSlNo", typeof(string));
                DtData2.Columns.Add("ProductCode", typeof(String));
                DtData2.Columns.Add("Accepted", typeof(int));
                DtData2.Columns.Add("SlNo", typeof(int));

                SW.SetFunctionalrights("Production", "Return To Store");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid1();
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Product":
                        if (CboProductType.Text == "FG")
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                           // string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity) as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo) as a where 1=1";

                            string sql = "select distinct * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity)as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b where a.ItemCode=b.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo Union All select a.InspNo,a.Jobcardno,a.ItemCode,d.CustomerPartNo,C.PartName,sum(a.Quantity)as Quantity,d.Uom from ViwFinalInspStorePnd a,Tbl_FlowProcessDt b,Tbl_FinalInspHd C,Tbl_ItemHd d where a.InspNo=c.InspNo and A.ItemCode=b.RetItemCode and a.Quantity>0 and B.ItemCode=D.ItemCode And C.SemiFinished=1 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,C.PartName,d.Uom,d.CustomerPartNo) as a where 1=1";
                            SW.SWComSearch(sql, "Product", "a.InspNo", "a.JobCardNo", this, "where", "Inspection No", "JobCard No", "Desc", "a.ItemCode", "Item Code", "a.CustomerPartNo", "Customer Part No", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", 0, "");
                        }
                        else if (CboProductType.Text == "Loose")
                        {
                            SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,a.Quantity,a.BinNo from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and  a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "' and a.TypeCode='FI' and a.ItemCode not like 'FG%'  and  a.JobCardNo in(select  distinct JobCardNo  from  ViwJobcard where ProductType='Loose')", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.BinNo", "Bin No", "", "", "", 0, "");
                        }
                        else if (CboProductType.Text == "Others")
                        {
                            SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,a.Quantity,a.BinNo from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and  a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "' and a.TypeCode='FI'  and   a.ItemCode not like 'FG%' and  a.JobCardNo not in(select  distinct SubAssJobCardNo  from  ViwJobcard)", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.BinNo", "Bin No", "", "", "", 0, "");
                        }
                        else if (CboProductType.Text == "NPD")
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            // string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity) as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo) as a where 1=1";

                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity)as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b where a.ItemCode=b.ItemCode and a.Quantity>0 and b.NPD='1'and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo Union All select a.InspNo,a.Jobcardno,a.ItemCode,d.CustomerPartNo,C.PartName,sum(a.Quantity)as Quantity,d.Uom from ViwFinalInspStorePnd a,Tbl_FlowProcessDt b,Tbl_FinalInspHd C,Tbl_ItemHd d where a.InspNo=c.InspNo and A.ItemCode=b.RetItemCode and a.Quantity>0 and B.ItemCode=D.ItemCode And C.SemiFinished=1 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,C.PartName,d.Uom,d.CustomerPartNo) as a where 1=1";
                            SW.SWComSearch(sql, "Product", "a.InspNo", "a.JobCardNo", this, "where", "Inspection No", "JobCard No", "Desc", "a.ItemCode", "Item Code", "a.CustomerPartNo", "Customer Part No", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", 0, "");
                        }
                        break;


                    case "InspNo":
                        if (CboProductType.Text == "FG")
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                           // string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity) as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo) as a where 1=1";

                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity)as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b where a.ItemCode=b.ItemCode and a.Quantity>0 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo Union All select a.InspNo,a.Jobcardno,a.ItemCode,d.CustomerPartNo,C.PartName,sum(a.Quantity)as Quantity,d.Uom from ViwFinalInspStorePnd a,Tbl_FlowProcessDt b,Tbl_FinalInspHd C,Tbl_ItemHd d where a.InspNo=c.InspNo and A.ItemCode=b.RetItemCode and a.Quantity>0 and B.ItemCode=D.ItemCode And C.SemiFinished=1 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,C.PartName,d.Uom,d.CustomerPartNo) as a where 1=1";
                            SW.SWComSearch(sql, "InspNo", "a.InspNo", "a.JobCardNo", this, "where", "Inspection No", "JobCard No", "Desc", "a.ItemCode", "Item Code", "a.CustomerPartNo", "Customer Part No", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", 0, "");
                        }
                        else if (CboProductType.Text == "Loose")
                        {
                            SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,a.Quantity,a.BinNo from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and  a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "' and a.TypeCode='FI' and a.ItemCode not like 'FG%'  and  a.JobCardNo in(select  distinct JobCardNo  from  ViwJobcard where ProductType='Loose')", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.BinNo", "Bin No", "", "", "", 0, "");
                        }
                        else if (CboProductType.Text == "Others")
                        {
                            SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,a.Quantity,a.BinNo from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and  a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "' and a.TypeCode='FI'  and   a.ItemCode not like 'FG%' and  a.JobCardNo not in(select  distinct SubAssJobCardNo  from  ViwJobcard)", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.CustomerPartNo", "Customer Part No", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.BinNo", "Bin No", "", "", "", 0, "");
                        }
                        else if (CboProductType.Text == "NPD")
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            // string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity) as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo) as a where 1=1";

                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ItemCode,b.CustomerPartNo,b.ItemName,sum(a.Quantity)as Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b where a.ItemCode=b.ItemCode and a.Quantity>0 and b.NPD='1'and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo Union All select a.InspNo,a.Jobcardno,a.ItemCode,d.CustomerPartNo,C.PartName,sum(a.Quantity)as Quantity,d.Uom from ViwFinalInspStorePnd a,Tbl_FlowProcessDt b,Tbl_FinalInspHd C,Tbl_ItemHd d where a.InspNo=c.InspNo and A.ItemCode=b.RetItemCode and a.Quantity>0 and B.ItemCode=D.ItemCode And C.SemiFinished=1 and a.LocationCode='" + TxtLocationCode.Text + "' Group by a.InspNo,a.Jobcardno,a.ItemCode,C.PartName,d.Uom,d.CustomerPartNo) as a where 1=1";
                            SW.SWComSearch(sql, "InspNo", "a.InspNo", "a.JobCardNo", this, "where", "Inspection No", "JobCard No", "Desc", "a.ItemCode", "Item Code", "a.CustomerPartNo", "Customer Part No", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", 0, "");
                        }
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RetStores":

                        if (string.IsNullOrEmpty(TxtSJobCard.Text) && !string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct EntryNo,EntryDate,ItemType from Tbl_RetStoreHd where LocationCode='" + TxtSLocCode.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and ItemType = '" + CmbSType.Text + "'  and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSJobCard.Text) && string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.JobCardNo = '" + TxtSJobCard.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSJobCard.Text) && string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.ProductCode = '" + txtProductCode.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSJobCard.Text) && !string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.JobCardNo = '" + TxtSJobCard.Text + "' and a.ItemType = '" + CmbSType.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                        else if (string.IsNullOrEmpty(TxtSJobCard.Text) && !string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.ProductCode = '" + txtProductCode.Text + "' and a.ItemType = '" + CmbSType.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSJobCard.Text) && string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.ProductCode = '" + txtProductCode.Text + "' and b.JobCardNo = '" + TxtSJobCard.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSJobCard.Text) && !string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.ProductCode = '" + txtProductCode.Text + "' and a.ItemType = '" + CmbSType.Text + "' and b.JobCardNo = '" + TxtSJobCard.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSJobCard.Text) && string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "desc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;


                        //if (string.IsNullOrEmpty(TxtSJobCard.Text) && !string.IsNullOrEmpty(CmbSType.Text))
                        //{
                        //    SW.SWComSearch("select distinct EntryNo,EntryDate,ItemType from Tbl_RetStoreHd where LocationCode='" + TxtSLocCode.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and ItemType = '" + CmbSType.Text + "'  and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSJobCard.Text) && !string.IsNullOrEmpty(CmbSType.Text))
                        //{
                        //    SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and b.JobCardNo = '" + TxtSJobCard.Text + "' and ItemType = '" + CmbSType.Text + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSJobCard.Text) && string.IsNullOrEmpty(CmbSType.Text))
                        //{
                        //    SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and b.JobCardNo = '" + TxtSJobCard.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSJobCard.Text) && string.IsNullOrEmpty(CmbSType.Text))
                        //{
                        //    SW.SWComSearch("select distinct a.EntryNo,EntryDate,ItemType from Tbl_RetStoreHd a,Tbl_RetStoreDt b where LocationCode='" + TxtSLocCode.Text + "' and a.EntryNo = b.EntryNo and AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "RetStores", "a.EntryNo", "EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "ItemType", "Type", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //break;

                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_RetStoreHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SJobCard":

                        if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.Jobcardno,a.ProductCode,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.Jobcardno,a.ProductCode,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }

                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode = '" + txtProductCode.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.Jobcardno,a.ProductCode,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.ProductCode = '" + txtProductCode.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }

                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode = '" + txtProductCode.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.Jobcardno,a.ProductCode,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode = '" + txtProductCode.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode = '" + txtProductCode.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode = '" + txtProductCode.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(txtProductCode.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        }
                        break;

                        //if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG")
                        //{
                        //    //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                        //    SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose")
                        //{
                        //    //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    SW.SWComSearch("select a.Jobcardno,a.ProductCode,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG")
                        //{
                        //    //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                        //    SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose")
                        //{
                        //    //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    SW.SWComSearch("select a.Jobcardno,a.ProductCode,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text))
                        //{
                        //    //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                        //    SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text))
                        //{
                        //    //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                        //    string sql = "select * from (select a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                        //    SW.SWComSearch(sql, "SJobCard", "a.InspNo", "a.JobCardNo", this, "", "Inspection No", "JobCard No", "Desc", "a.ProductCode", "Item Code", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", 0, "");
                        //}
                        //break;
                    case "ProductCode":

                        if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.ProductCode,a.Jobcardno,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "ProductCode", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.ProductCode,a.Jobcardno,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "ProductCode", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }

                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.JobCardNo = '" + TxtSJobCard.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select a.ProductCode, a.Jobcardno,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.JobCardNo = '" + TxtSJobCard.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }

                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "FG" && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.JobCardNo = '" + TxtSJobCard.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and c.ItemType = '" + CmbSType.Text + "' and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && CmbSType.Text == "Loose" && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //  SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,tbl_itemhd b,ViwJobCard c  where a.ItemCode=b.ItemCode and a.JobCardNo=c.SubAssJobCardNo and a.ItemCode=c.SubItemCode and a.Quantity>0 and c.ProductType='Loose'  and a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select  a.ProductCode,a.Jobcardno,b.ItemName,a.ReturnQty,a.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c where a.ProductCode=b.ItemCode and c.LocationCode='" + TxtSLocCode.Text + "' and c.ItemType = '" + CmbSType.Text + "' and a.EntryNo = '" + TxtSEntNo.Text + "' and a.JobCardNo = '" + TxtSJobCard.Text + "' and a.EntryNo = c.EntryNo and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "ProductCode", "a.JobCardNo", "a.ProductCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.ReturnQty", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                            //   SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,a.Uom from tbl_partstock a,ViwItemDetails b  where a.ItemCode=b.ItemCode and   a.Quantity>0  and a.LocationCode='" + TxtLocationCode.Text + "'  and  b.MainGroup<>'FG' ", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.JobCardNo = '" + TxtSJobCard.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (!string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.EntryNo = '" + TxtSEntNo.Text + "' and a.JobCardNo = '" + TxtSJobCard.Text + "' and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
                        else if (string.IsNullOrEmpty(TxtSEntNo.Text) && string.IsNullOrEmpty(CmbSType.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                        {
                            //SW.SWComSearch("select a.Jobcardno,a.ItemCode,b.ItemName,a.Quantity,b.Uom from ViwFinalInspStorePnd a,tbl_itemhd b  where a.ItemCode=b.ItemCode and  a.Quantity>0 and  a.LocationCode='" + TxtLocationCode.Text + "'", "Product", "a.JobCardNo", "a.ItemCode", this, "where", "Job Card No", "ProductCode", "Desc", "b.ItemName", "Product Name", "a.Quantity", "Stock Qty", "b.Uom", "Uom", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.Jobcardno,a.ProductCode,b.ItemName,sum(a.ReturnQty) as Quantity,b.Uom from Tbl_RetStoreDt a,tbl_itemhd b,Tbl_RetStoreHd c  where a.EntryNo=c.EntryNo and a.ProductCode=b.ItemCode and  c.LocationCode='" + TxtSLocCode.Text + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103) Group by a.InspNo,a.Jobcardno,a.ProductCode,b.ItemName,b.Uom) as a";
                            SW.SWComSearch(sql, "ProductCode", "a.JobCardNo", "a.ProductCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Quantity", "Quantity", "a.Uom", "Uom", "", "", "", "", "", 0, "");
                        }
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmitNew.Text == "&Submit")
            {
                LblHp.Visible = true;
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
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
                if (BtnSubmitNew.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHp.Visible = false;
            if (BtnSubmitNew.Text == "&Submit")
            {
                CodeGen();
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
                        TxtlocationName.Text = FrmView.ListSubVar;
                        CboProductType.Text = "FG";
                        CodeGen();
                        GrdRetToStore.Focus();
                        break;

                    case "SJobCard":
                        if (CmbSType.Text == "FG")
                        {
                            TxtSJobCard.Text = FrmView.ListSubVar;
                        }
                        else if (CmbSType.Text == "Loose")
                        {
                            TxtSJobCard.Text = FrmView.listvar;
                        }
                        else
                        {
                            TxtSJobCard.Text = FrmView.ListSubVar;
                        }
                        break;

                    case "ProductCode":
                        if (CmbSType.Text == "FG")
                        {
                            txtProductCode.Text = FrmView.ListSubVar;
                        }
                        else if (CmbSType.Text == "Loose")
                        {
                            txtProductCode.Text = FrmView.listvar;
                        }
                        else
                        {
                            txtProductCode.Text = FrmView.ListSubVar;
                        }
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "RetStores":
                        TxtSEntNo.Text = FrmView.listvar;
                        break;
                    case "InspNo":
                        TxtPoNo.Text = FrmView.listvar;
                        break;
                        

                    case "Product":
                            int  RowCount = GrdRetToStore.RowCount;

                            if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
                            {

                                if ((GrdRetToStore.CurrentCell.RowIndex + 1) == RowCount)
                                {
                                    if (SW.SWGridCheckReaptedThree(GrdRetToStore, FrmView.listvar,FrmView.ListSubVar,FrmView.ListSubVar1, 0,1,2))
                                    {
                                        RowCount = GrdRetToStore.RowCount;

                                        DataTable DS = new DataTable();
                                        DS = BL.SelectRetToStores("Selectbatch", FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar1, "", "", "", "", "");
                                             if (DS.Rows.Count > 0)
                                        {

                                            for (int i = 0; i < DS.Rows.Count; i++)
                                            {
                                                GrdRetToStore.Rows.Add();
                                                GrdRetToStore.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[5].Value =DS.Rows[i]["Quantity"].ToString();
                                                GrdRetToStore.Rows[RowCount - 1].Cells[9].Value = DS.Rows[i]["BatchNo"].ToString();
                                                RowCount = GrdRetToStore.RowCount;
                                                 
                                            }
                                        }

                                       
                                       

                                        GrdRetToStore.Rows[RowCount - 1].Cells[6].Selected = true;
                                        GrdRetToStore.CurrentCell = GrdRetToStore.Rows[RowCount - 1].Cells[6];
                                    }
                                    else
                                    {
                                        MessageBox.Show("This  InspectionNo/JobCardNo/Item Already Exists", SW.strCompanyName);
                                    }
                                }
                                else
                                {
                                    if (SW.SWGridCheckReaptedThree(GrdRetToStore, FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar1, 0, 1, 2))
                                    {
                                        RowCount = GrdRetToStore.RowCount;
                                        DataTable DS = new DataTable();
                                        DS = BL.SelectRetToStores("Selectbatch", FrmView.listvar, FrmView.ListSubVar, FrmView.ListSubVar1, "", "", "", "", "");
                                        if (DS.Rows.Count > 0)
                                        {

                                            for (int i = 0; i < DS.Rows.Count; i++)
                                            {
                                                GrdRetToStore.Rows.Add();
                                                GrdRetToStore.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar3;
                                                GrdRetToStore.Rows[RowCount - 1].Cells[5].Value = DS.Rows[i]["Quantity"].ToString();
                                                GrdRetToStore.Rows[RowCount - 1].Cells[9].Value = DS.Rows[i]["BatchNo"].ToString();
                                                RowCount = GrdRetToStore.RowCount;

                                            }
                                        }
                                        //GrdRetToStore.CurrentRow.Cells[0].Value = FrmView.listvar;
                                        //GrdRetToStore.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                        //GrdRetToStore.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                        //GrdRetToStore.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                                        //GrdRetToStore.CurrentRow.Cells[4].Value = FrmView.ListSubVar3;
                                        //GrdRetToStore.CurrentRow.Cells[5].Value = FrmView.ListSubVar4;
                                        GrdRetToStore.CurrentRow.Cells[6].Selected = true;
                                        GrdRetToStore.CurrentCell = GrdRetToStore.CurrentRow.Cells[6];
                                    }
                                    else
                                    {
                                        MessageBox.Show("This InspectionNo Already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                    }
                                }
                            }
                            else
                            {
                                if ((GrdRetToStore.CurrentCell.RowIndex + 1) == RowCount)
                                {
                                    if (SW.SWGridCheckReaptedThree(GrdRetToStore, FrmView.listvar,FrmView.ListSubVar, FrmView.ListSubVar4, 1,2,8))
                                    {
                                        RowCount = GrdRetToStore.RowCount;
                                        GrdRetToStore.Rows.Add();
                                        GrdRetToStore.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                        GrdRetToStore.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                        GrdRetToStore.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                        GrdRetToStore.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                        GrdRetToStore.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar3;
                                        GrdRetToStore.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar4;
                                        GrdRetToStore.Rows[RowCount - 1].Cells[6].Selected = true;
                                        GrdRetToStore.CurrentCell = GrdRetToStore.Rows[RowCount - 1].Cells[6];
                                    }
                                    else
                                    {
                                        MessageBox.Show("This JobCardNo & Item & BinNo  Already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                    }
                                }
                                else
                                {
                                    if (SW.SWGridCheckReaptedThree(GrdRetToStore, FrmView.listvar, FrmView.ListSubVar,FrmView.ListSubVar4, 1, 2,8))
                                    {

                                        GrdRetToStore.CurrentRow.Cells[1].Value = FrmView.listvar;
                                        GrdRetToStore.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                        GrdRetToStore.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                        GrdRetToStore.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                        GrdRetToStore.CurrentRow.Cells[5].Value = FrmView.ListSubVar3;
                                        GrdRetToStore.CurrentRow.Cells[8].Value = FrmView.ListSubVar4;
                                        GrdRetToStore.CurrentRow.Cells[6].Selected = true;
                                        GrdRetToStore.CurrentCell = GrdRetToStore.CurrentRow.Cells[6];
                                    }
                                    else
                                    {
                                        MessageBox.Show("This JobCardNo & Item & BinNo  Already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                    }
                                }
                            
                            }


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

        private void FrmReturnToStore_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Return To Store");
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

        private void FrmReturnToStore_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void FrmReturnToStore_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmReturnToStore_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "ReturnToStore", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "ReturnToStore", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void GridRTS_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GridRTS);
        }

        private void GridRTS_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GridRTS);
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
            if (StrAction == "Save")
            {
               CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("InspNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProductCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReturnQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("BinNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Batchno", typeof(string)));

            for (int i = 0; i <GrdRetToStore.Rows.Count-1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["InspNo"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[0].Value);
                DRow["JobCardNo"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[1].Value);
                DRow["ProductCode"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[2].Value);
                DRow["StockQty"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[5].Value);
                DRow["ReturnQty"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[6].Value);
                DRow["BinNo"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[8].Value);
                DRow["Batchno"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[9].Value);
                DRow["SINO"] = Convert.ToInt32(i);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.RetToStores(com.ToString(),TxtEntDate.Text,TxtLocationCode.Text, TxtEntNo.Text.Substring(2,4),
            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), TxtAccYear.Text, FlagType,CboProductType.Text, DtAllocate, DtAllocate2);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Entry No" + " " + TxtEntNo.Text.Substring(2, 4) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData2.Rows.Clear();
                if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    
                    FrmRptView frmrep = new FrmRptView("Reports\\ReturntoStore.rpt", ("({Tbl_RetStoreHd.EntryNo} = '") + com + "')", "Bt", "", "", 0, "");
                    frmrep.Show();
                    frmrep.BringToFront();
                }
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Return To Store");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                GrdRetToStore.Rows.Clear();
                GrdSerialNo.Rows.Clear();
                DtData2.Rows.Clear();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
               

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmitNew.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    DataTable DtInc = new DataTable();

                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    DtInc = BL.SelectRetToStores("MaxIncNo", "",TxtAccYear.Text,TxtLocationCode.Text,"","","","","");
                    if (DtInc.Rows.Count > 0)
                    {
                        int inc = Convert.ToInt32(DtInc.Rows[0]["IncNo"]);
                        if (inc == 0)
                        {
                            TxtEntNo.Text = "RS0001";
                        }
                        else
                        {
                            TxtEntNo.Text = "RS" + Convert.ToString(String.Format("{0:D4}", inc + 1));
                        }
                    }
                    
                    TxtEntDate.Text =SW.SWDateNow().ToString("dd/MM/yyyy");
           
                }
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmitNew.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    DataTable DtInc = new DataTable();
                    DtInc = BL.SelectRetToStores("MaxIncNo", "", TxtAccYear.Text, TxtLocationCode.Text,"","","","","");
                    if (DtInc.Rows.Count > 0)
                    {
                        int inc = Convert.ToInt32(DtInc.Rows[0]["IncNo"]);
                        if (inc == 0)
                        {
                            TxtEntNo.Text = "RS0001";
                        }
                        else
                        {
                            TxtEntNo.Text = "RS" + Convert.ToString(String.Format("{0:D4}", inc + 1));
                        }
                    }
                    
                }
            }
        }
        private void FillGrid()
        {
            
            DataTable dt = new DataTable();
            //GrdType.Rows.Clear();
            dt = BL.SelectRetToStores("FillGrid",TxtSEntNo.Text,MdlAuto.StrAccYear,TxtSLocCode.Text,CmbSType.Text,TxtSJobCard.Text,txtProductCode.Text,TxtFrom.Text,TxtTo.Text);
            if (dt.Rows.Count > 0)
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dt;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dt;
                GrdType.Refresh();
            }
               /* GrdType.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = dt.Rows[i]["ItemType"].ToString();
                    GrdType.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                }*/
            
            
        }

        private void FillGrid1()
        {

            DataTable dt = new DataTable();
           // GrdType.Rows.Clear();
            dt = BL.SelectRetToStores("FillGrid1", "",MdlAuto.StrAccYear, "", "","", "", "", "");
            if (dt.Rows.Count > 0)
            {
                GrdType.DataSource = dt;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.DataSource = dt;
                GrdType.Refresh();
            }
               /* GrdType.Rows.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[i].Cells[0].Value = dt.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(dt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = dt.Rows[i]["ItemType"].ToString();
                    GrdType.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                }*/
            

        }

        private void GrdRetToStore_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //int SelectedRow = GrdRetToStore.Row;
                //if (GrdRetToStore.ColSel == 1)
                //{
                //    Callsearch("Product");
                //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                //    FrmV.Show(this);
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnCancelNew_Click(object sender, EventArgs e)
        {
            SW.SetFunctionalrights("Production", "Return To Store");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                GrdRetToStore.Rows.Clear();
                GrdSerialNo.Rows.Clear();
                DtData2.Rows.Clear();
              
                BtnSubmitNew.Text = "&Submit";
                StrAction = "Save";
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtLocationCode.Focus();
                CboProductType.Text = "FG";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdRetToStore.Rows.Clear();
                    StrAction = "Save";
                    TxtSLocCode.Clear();
                    TxtSLocName.Clear();
                    TxtSJobCard.Clear();
                    CmbSType.SelectedIndex = -1;
                    TxtSEntNo.Clear();
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    SW.SetFunctionalrights("Production", "Return To Store");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                }
                else 
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        FillGrid();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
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

        public void DisplayDtTable(String EntryNo,String Type)
        {
            DataTable dtdisp = new DataTable();
            GrdRetToStore.Rows.Clear();
            dtdisp = BL.SelectRetToStores("SelectDt", EntryNo,"","","","","","","");
            if (dtdisp.Rows.Count > 0)
            {
                for(int i=0;i<dtdisp.Rows.Count;i++)
                {
                    GrdRetToStore.Rows.Add();
                    GrdRetToStore.Rows[i].Cells[0].Value = dtdisp.Rows[i]["InspNo"].ToString();
                    GrdRetToStore.Rows[i].Cells[1].Value = dtdisp.Rows[i]["JobCardNo"].ToString();
                    GrdRetToStore.Rows[i].Cells[2].Value = dtdisp.Rows[i]["ProductCode"].ToString();
                    string Item = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", dtdisp.Rows[i]["ProductCode"].ToString());
                    GrdRetToStore.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "tbl_ItemHd", "ItemCode", Item);
                    GrdRetToStore.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "tbl_ItemHd", "ItemCode", Item);
                    GrdRetToStore.Rows[i].Cells[5].Value = dtdisp.Rows[i]["StockQty"].ToString();
                    GrdRetToStore.Rows[i].Cells[6].Value = dtdisp.Rows[i]["ReturnQty"].ToString();
                    GrdRetToStore.Rows[i].Cells[7].Value = dtdisp.Rows[i]["Uom"].ToString();
                    GrdRetToStore.Rows[i].Cells[8].Value = dtdisp.Rows[i]["BinNo"].ToString();
                    GrdRetToStore.Rows[i].Cells[9].Value = dtdisp.Rows[i]["Batchno"].ToString();
                }
            }
            
        }



        public void DisplaySlNoTable(String EntryNo, String Type)
        {
            DtData2 = BL.SelectRetToStores("SelectSlNo",EntryNo,"", "","", "", "","","");
             
        }
        private void GrdType_Click(object sender, EventArgs e)
        {
            
        }

        private void GrdRetToStore_LeaveCell(object sender, EventArgs e)
        {
            //int SelectedRow = GrdRetToStore.RowSel;
            //if (SelectedRow >= 1)
            //{
            //    //if (Convert.ToString(GrdRetToStore[SelectedRow, 4]) != "" && Convert.ToString(GrdRetToStore[SelectedRow, 5]) != "")
            //    //{
            //        if (Convert.ToDouble(GrdRetToStore[SelectedRow, 5]) > Convert.ToDouble(GrdRetToStore[SelectedRow, 4]))
            //        {
            //            MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
            //            GrdRetToStore[SelectedRow, 5] = 0.00;
            //        }
            //    //}
            //}
        }

        private void TxtlocationName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtlocationName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

        }

        private void TxtSEntNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("RetStores");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.Show(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RetStores");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("RetStores");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRetToStore_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;

                if ((int)e.KeyCode == keyCode)
                {
                    if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
                    {
                        if (GrdRetToStore.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Product");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                            FrmV.Show(this);
                        }
                    }
                    else if (CboProductType.Text == "Loose")
                    {
                        if (GrdRetToStore.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("Product");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                            FrmV.Show(this);
                        }
                
                    }

                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value)))
                    {
                        String JobCardNo, InspNo;
                        InspNo = Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value);
                        JobCardNo = Convert.ToString(GrdRetToStore.CurrentRow.Cells[1].Value);
                        InnerDataDelMainSl(DtData2,InspNo, JobCardNo);
                        
                        SW.STRowDelete(GrdRetToStore);
                    
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRetToStore.Rows.Insert(GrdRetToStore.CurrentRow.Index, DataGrid);
                }

                
                if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[4].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[5].Value)))
                {

                    if (Convert.ToDouble(GrdRetToStore.CurrentRow.Cells[6].Value) > Convert.ToDouble(GrdRetToStore.CurrentRow.Cells[5].Value))
                    {
                        MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
                        GrdRetToStore.CurrentRow.Cells[6].Value = "0.0";
                    }

                }
                 
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSubmitNew_Click(object sender, EventArgs e)
        {
            try
            {



                if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
                {
                    if (ChkInnerQty() == false)
                    {
                        return;
                    }
                }
              
                if (ChkStkQty() == false)
                {
                    return;
                }
                if (BtnSubmitNew.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {
                     
                    
                    
                    StrAction = "Update";
                    
                    string LocCode = SW.SWGet_Name("LocationCode", "Tbl_RetStoreHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());

                    DataTable DtInc = new DataTable();
                    DataTable DtMaxInc = new DataTable();

                    DtInc = BL.SelectRetToStores("IncNo",TxtLocationCode.Text+""+TxtEntryNo.Text+"/"+TxtAccYear.Text,SWOT_MFG.MdlAuto.StrAccYearNew, LocCode, "", "","","","");
                    DtMaxInc = BL.SelectRetToStores("MaxIncNo", TxtLocationCode.Text + "" + TxtEntryNo.Text + "/" + TxtAccYear.Text, SWOT_MFG.MdlAuto.StrAccYearNew, LocCode, "","", "","","");

                    if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                    {
                        string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        if (VarInc != VarIncMax)
                        {
                            MessageBox.Show("Update not allow", CompanyName);
                            StrAction = "Update";
                            return;

                        }
                    }
                    
                   
                }

                if (SW.ValidateForm(this))
                {
                    for (int i = 0; i < GrdRetToStore.Rows.Count - 1; i++)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[i].Cells[5].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[i].Cells[6].Value)))
                        {

                            if (Convert.ToDouble(GrdRetToStore.Rows[i].Cells[6].Value) > Convert.ToDouble(GrdRetToStore.Rows[i].Cells[5].Value))
                            {
                                MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
                                GrdRetToStore.Rows[i].Cells[6].Value = "0.0";
                            }

                        }
                    }

                    for (int i = 0; i < GrdRetToStore.Rows.Count - 1; i++)
                    {
                        if (Convert.ToString(GrdRetToStore.Rows[i].Cells[0].Value) != "")
                        {

                            if (Convert.ToDouble(GrdRetToStore.Rows[i].Cells[6].Value) > 0)
                                {
                                    CheckStockQtyItemWise(i);
                                }
                            
                        }
                    }
                    if (SW.SWGridValidate(GrdRetToStore))
                    {

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                TxtSJobCard.Clear();
                txtProductCode.Clear();
                CmbSType.SelectedIndex = -1;
                TxtSEntNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
                TxtSEntNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }             
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void dateTimePicker1_KeyPress(object sender, KeyPressEventArgs e)
        {
            
        }

        private void TxtSEntNo_TextChanged(object sender, EventArgs e)
        {
               
        }

        private void GrdRetToStore_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (Convert.ToString(GrdRetToStore[SelectedRow, 4]) != "" && Convert.ToString(GrdRetToStore[SelectedRow, 5]) != "")
            //{
            //    if (Convert.ToDouble(GrdRetToStore[SelectedRow, 5]) > Convert.ToDouble(GrdRetToStore[SelectedRow, 4]))
            //    {
            //        MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
            //        GrdRetToStore[SelectedRow, 5] = 0.00;
            //    }
            //}
        }


        private bool ChkStkQty()
        {

            bool ChkQty = true;


            for (int i = 0; i < GrdRetToStore.RowCount - 1; i++)
            {
                string inspNo = Convert.ToString(GrdRetToStore.Rows[i].Cells[0].Value);

                string JobCardNo = Convert.ToString(GrdRetToStore.Rows[i].Cells[1].Value);
                string ProductCode = Convert.ToString(GrdRetToStore.Rows[i].Cells[2].Value);
                string Batchno = Convert.ToString(GrdRetToStore.Rows[i].Cells[9].Value);
                Double ReturnQty = Convert.ToDouble(GrdRetToStore.Rows[i].Cells[5].Value);
                if (ReturnQty > 0)
                {
                    DataTable DTMain = new DataTable();
                    DataTable DTMainUpdate = new DataTable();

                    if (CboProductType.Text == "Loose")
                    {
                        DTMain = BL.SelectRetToStores("ChkStockLoose", "", "", TxtLocationCode.Text, inspNo, JobCardNo, ProductCode, Batchno, "");
                        DTMainUpdate = BL.SelectRetToStores("ChkStockUpdate", TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text, "", TxtLocationCode.Text, inspNo, JobCardNo, ProductCode, Batchno, "");

                    }
                    else if ( CboProductType.Text == "Others")
                    {
                        DTMain = BL.SelectRetToStores("ChkStockOthers", "", "", TxtLocationCode.Text, inspNo, JobCardNo, ProductCode, Batchno, "");
                        DTMainUpdate = BL.SelectRetToStores("ChkStockUpdate", TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text, "", TxtLocationCode.Text, inspNo, JobCardNo, ProductCode, Batchno, "");

                    }
                    else if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
                    {
                        DTMain = BL.SelectRetToStores("ChkStockFG", "", "", TxtLocationCode.Text, inspNo, JobCardNo, ProductCode, Batchno, "");
                        DTMainUpdate = BL.SelectRetToStores("ChkStockUpdate", TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text, "", TxtLocationCode.Text, inspNo, JobCardNo, ProductCode, Batchno, "");
                    }


                    if (BtnSubmitNew.Text == "&Submit")
                    {
                        if (DTMain.Rows.Count > 0)
                        {
                            if (Convert.ToDouble(DTMain.Rows[0]["Quantity"]) >= ReturnQty)
                            {
                                ChkQty = true;
                            }
                            else
                            {
                                MessageBox.Show("Avaliable StkQty is," + Convert.ToDouble(DTMain.Rows[0]["Quantity"]) + "" + " " + "Please Refresh the Process", SW.strCompanyName);
                                ChkQty = false;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Avaliable StkQty is," + 0.00 + "" + " " + "Please Refresh the Process", SW.strCompanyName);
                            ChkQty = false;
                        }
                    }
                    else
                    {
                        Double Qty = 0.00;
                        if (DTMain.Rows.Count > 0)
                        {
                            Qty = Convert.ToDouble(DTMain.Rows[0]["Quantity"]);
                        }
                        else
                        {
                            Qty = 0.00;
                        }
                        Double SaveQty = 0.00;
                        if (DTMainUpdate.Rows.Count > 0)
                        {
                            SaveQty = Convert.ToDouble(DTMainUpdate.Rows[0]["returnQty"]);
                        }
                        else
                        {
                            SaveQty = 0.00;
                        }


                        if (Convert.ToDouble(Qty + SaveQty) >= ReturnQty)
                        {
                            ChkQty = true;
                        }
                        else
                        {
                            MessageBox.Show("Avaliable StkQty is," + Convert.ToDouble(Qty + SaveQty) + "" + " " + "Please Refresh the Process", SW.strCompanyName);
                            ChkQty = false;
                        }
                    }


                }


            }

            return ChkQty;



        }
        

        private void TxtEntDate_KeyPress(object sender, KeyPressEventArgs e)
        {
             e.Handled = true;

             //int keyascii = 0;
             //keyascii = Convert.ToInt32(e.KeyChar);
             //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
             //{
             //    if (SW.SWDateChar(keyascii) != 0)
             //    {
             //        e.Handled = true;
             //        SW.SWDate(keyascii, TxtEntDate);
             //    }
             //    else
             //    {
             //        e.Handled = true;
             //    }
             //}
             //else
             //{
             //    e.Handled = false;
             //}
        }

        private void CboProductType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CboProductType_SelectedValueChanged(object sender, EventArgs e)
        {
            GrdRetToStore.Rows.Clear();

            if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
            {
                GrdRetToStore.Columns[0].Visible = true;
            }
            else
            {
                GrdRetToStore.Columns[0].Visible = false;
            
            }
        }


        private void InnerDataDelMainSl(DataTable DT1,string InspNo, string JobCardNo)
        {
            try
            {
                string EntryNo = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if (DtData2.Rows[j - 1]["EntryNo"].ToString() == EntryNo && DtData2.Rows[j - 1]["InspNo"].ToString() == InspNo && DtData2.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo)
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

        private void GrdRetToStore_DoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
                {
                    if (GrdRetToStore.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.Show(this);
                    }
                }
                else
                {
                    if (GrdRetToStore.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("Product");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.Show(this);
                    }
                
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {
            try
            {
                CellCalc();
                Double TotSlQty = 0;
                TotSlQty = Convert.ToDouble(TxtSlAccpQty.Text);
                if (Convert.ToDouble(txtSReturnQty.Text) == TotSlQty)
                {


                    InnerDataDelMainSl(DtData2,txtSInspectionNo.Text, txtSJobCardNo.Text);

                    for (int i = 0; i < GrdSerialNo.RowCount - 1; i++)
                    {
                        if (Convert.ToBoolean(GrdSerialNo.Rows[i].Cells[4].Value) == true)
                        {
                            String com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;
                            DRowSl = DtData2.NewRow();
                            DRowSl["EntryNo"] = Convert.ToString(com);
                            DRowSl["InspNo"] = Convert.ToString(txtSInspectionNo.Text);
                            DRowSl["JobCardNo"] = Convert.ToString(txtSJobCardNo.Text);
                            DRowSl["ProductCode"] = Convert.ToString(txtSProductCode.Text);
                            DRowSl["MfgLocation"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[0].Value);
                            DRowSl["BatchNo"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[1].Value);
                            DRowSl["SerialNo"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[2].Value);
                            DRowSl["BSlNo"] = Convert.ToString(GrdSerialNo.Rows[i].Cells[3].Value);
                            if (Convert.ToBoolean(GrdSerialNo.Rows[i].Cells[4].Value) == true)
                            {
                                DRowSl["Accepted"] = "1";
                            }
                            else
                            {
                                DRowSl["Accepted"] = "0";
                            }
                            DRowSl["SlNo"] = Convert.ToInt32(i + 1);
                            DtData2.Rows.Add(DRowSl);
                            DtAllocate2 = DtData2;
                        }
                    }

                    PnlSerialNo.Visible = false;
                    PnlMain.Visible = true;
                }
                else
                {
                    MessageBox.Show("Selected Quantity is not equal with Total Quantity", SW.strCompanyName);
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }

        }


        private void CellCalc()
        {

            int count = 0;

            for (int k = 0; k < GrdSerialNo.Rows.Count - 1; k++)
            {
                if (Convert.ToBoolean(GrdSerialNo.Rows[k].Cells[4].Value) == true)
                {
                    count++;
                }

                TxtSlAccpQty.Text = count.ToString();

            }
        }

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {
            GrdType.Rows.Clear();
            PnlSerialNo.Visible = false;
            PnlMain.Visible = true;
        }

        private void GrdRetToStore_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (CboProductType.Text == "FG")
            {

                if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[1].Value)))
                {

                    if (GrdRetToStore.CurrentCell.ColumnIndex == 7 && Convert.ToDouble(GrdRetToStore.CurrentRow.Cells[6].Value) > 0)
                    {

                        PnlMain.Visible = false;
                        PnlSerialNo.Visible = true;

                        SW.SWGridColor(GrdSerialNo);
                        SW.SWRowHeaderNo(GrdSerialNo);

                        if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[1].Value)))
                        {

                            txtSJobCardNo.Text = Convert.ToString(GrdRetToStore.CurrentRow.Cells[1].Value);
                            txtSInspectionNo.Text = Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value);
                            txtSProductCode.Text = Convert.ToString(GrdRetToStore.CurrentRow.Cells[2].Value);
                            txtSProductName.Text = Convert.ToString(GrdRetToStore.CurrentRow.Cells[4].Value);
                            txtSReturnQty.Text = Convert.ToString(GrdRetToStore.CurrentRow.Cells[6].Value);

                            if (BtnSubmit.Text == "&Submit")
                            {

                                DataTable dt = new DataTable();
                                dt = BL.SelectRetToStores("SlNo", "", TxtAccYear.Text, TxtLocationCode.Text, Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value), Convert.ToString(GrdRetToStore.CurrentRow.Cells[1].Value), Convert.ToString(GrdRetToStore.CurrentRow.Cells[2].Value), "", "");
                                GrdSerialNo.Rows.Clear();
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        GrdSerialNo.Rows.Add();
                                        GrdSerialNo.Rows[i].Cells[0].Value = dt.Rows[i]["MfgLocation"].ToString();
                                        GrdSerialNo.Rows[i].Cells[1].Value = dt.Rows[i]["BatchNo"].ToString();
                                        GrdSerialNo.Rows[i].Cells[2].Value = dt.Rows[i]["SerialNo"].ToString();
                                        GrdSerialNo.Rows[i].Cells[3].Value = dt.Rows[i]["BSlNo"].ToString();

                                    }
                                }
                            }
                            else
                            {

                                if (DtData2.Rows.Count >= 1)
                                {

                                    FillInnerGridSl(DtData2, "DtData2", txtSJobCardNo.Text, txtSProductCode.Text);
                                }
                            }
                        }


                    }

                }
            }

        }


        private void FillInnerGridSl(DataTable DataTab, string st,string JobCardNo,string PartCode)
        {
            try
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData2")
                {

                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    GrdSerialNo.Rows.Clear();
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData2.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData2.Rows[inti]["InspNo"].ToString() == txtSInspectionNo.Text & DtData2.Rows[inti]["JobCardNo"].ToString() == JobCardNo.ToString() & DtData2.Rows[inti]["ProductCode"].ToString()== PartCode.ToString())
                        {
                            GrdSerialNo.Rows.Add();
                            GrdSerialNo.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocation"].ToString();
                            GrdSerialNo.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                            GrdSerialNo.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["SerialNo"].ToString();
                            GrdSerialNo.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["BSlNo"].ToString();

                            if (Convert.ToInt32(DataTab.Rows[inti]["Accepted"]) == 1)
                            {
                                GrdSerialNo.Rows[intr].Cells[4].Value = true;
                            }


                            intr += 1;
                        }
                    }
                }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRetToStore_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdRetToStore);
        }

        private void GrdRetToStore_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdRetToStore);
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdType_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void TxtSlAccpQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        StrAction = "Update";
                        BtnSubmitNew.Text = "&Update";
                        SW.SetFunctionalrights("Production", "Return To Store");
                        SW.SWFormButtonStatus(this, "Update");
                        
                        //TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_RetStoreHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());
                        TxtLocationCode.Text = Convert.ToString(GrdType.CurrentRow.Cells[6].Value);
                        TxtlocationName.Text = Convert.ToString(GrdType.CurrentRow.Cells[3].Value);
                        string[] Entryno = Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString().Split("/".ToCharArray());
                        TxtEntNo.Text = Entryno[0].Substring(Convert.ToUInt16(TxtLocationCode.Text.Length)); ;
                        TxtAccYear.Text = Entryno[1];
                        TxtEntDate.Text = Convert.ToDateTime(GrdType.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");

                        CboProductType.Text = SW.SWGet_Name("ItemType", "Tbl_RetStoreHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplaySlNoTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectSlNo");
                       
                        tabControl1.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Production", "Return To Store");
                        SW.SWFormButtonStatus(this, "Delete");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                      
                        
                        string LocCode = SW.SWGet_Name("LocationCode", "Tbl_RetStoreHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value).ToString());
                     
                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();

                        DtInc = BL.SelectRetToStores("IncNo",Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"",LocCode,"","","","","");
                        DtMaxInc = BL.SelectRetToStores("MaxIncNo",Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"",LocCode,"","","","","");

                        if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        {
                            string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                            string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                            if (VarInc != VarIncMax)
                            {
                                MessageBox.Show("Delete not allow", CompanyName);
                                return;

                            }
                        }
                        
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            String IncNo = SW.SWGet_Name("IncNo", "Tbl_RetStoreHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                            DeleteDtData = BL.SelectRetToStores("Delete", Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"",LocCode,"","","","","");
                            
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Entry No " + IncNo + " " + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSEntNo.Clear();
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

        private void ChkSlAccQty_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkSlAccQty.Checked == true)
            {
                for (int i = 0; i < GrdSerialNo.Rows.Count - 1; i++)
                {
                    GrdSerialNo.Rows[i].Cells[4].Value = true;

                }
                CellCalc();
            }
            else
            {
                for (int i = 0; i < GrdSerialNo.Rows.Count - 1; i++)
                {
                    GrdSerialNo.Rows[i].Cells[4].Value = false;
                }
                CellCalc();
            }
        }

        private void GrdRetToStore_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[5].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.CurrentRow.Cells[6].Value)))
            {

                if (Convert.ToDouble(GrdRetToStore.CurrentRow.Cells[6].Value) > Convert.ToDouble(GrdRetToStore.CurrentRow.Cells[5].Value))
                    {
                        MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
                        GrdRetToStore.CurrentRow.Cells[6].Value = "0.0";
                    }
                
            }

            if (GrdRetToStore.CurrentCell.ColumnIndex == 5 || GrdRetToStore.CurrentCell.ColumnIndex == 6)
            {
                if (Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value) != "")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[GrdRetToStore.CurrentRow.Index].Cells[6].Value)))
                    {
                        if (Convert.ToDouble(GrdRetToStore.Rows[GrdRetToStore.CurrentRow.Index].Cells[6].Value) > 0)
                        {
                            CheckStockQtyItemWise(GrdRetToStore.CurrentRow.Index);
                        }
                    }
                }
            }
        }

        private void GrdSerialNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSerialNo.CurrentCell.ColumnIndex == 4)
            {
                CellCalc();
            
            }


        }


        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("InspNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReturnQty", typeof(double)));
            DTMain.Columns.Add(new DataColumn("Batchno", typeof(string)));


            for (int i = 0; i < GrdRetToStore.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["InspNo"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[0].Value);
                DRow1["JobCardNo"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[1].Value);
                DRow1["ReturnQty"] = Convert.ToDouble(GrdRetToStore.Rows[i].Cells[5].Value);
                DRow1["Batchno"] = Convert.ToString(GrdRetToStore.Rows[i].Cells[5].Value);
                DTMain.Rows.Add(DRow1);
            }

            DataSet DS = new DataSet();
            DS = BL.ChkRetStoreInnerQty("", DTMain, DtData2, "InnerChk");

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
            DTMain.Rows.Clear();
            return ChkQty;
        }

        private void CboProductType_SelectedIndexChanged(object sender, EventArgs e)
        {
            GrdRetToStore.Rows.Clear();
            if (CboProductType.Text == "FG" || CboProductType.Text == "NPD")
            {
                GrdRetToStore.Columns[0].Visible = true;
            }
            else
            {
                GrdRetToStore.Columns[0].Visible = false;

            }
        }

        private void TxtSLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, LblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSLocName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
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

        private void TxtSLocName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

        private void TxtSLocName_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSLocName_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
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

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom.Text != "")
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
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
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
                LblSDate.Visible = false;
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
                LblSDate.Visible = false;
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

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
           
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo.Text != "")
                {
                    if (TxtFrom.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                        {
                            TxtTo.Text = "";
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

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void TxtSJobCard_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSJobCard, LblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SJobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
            LblEdit.Visible = false;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void CmbSType_SelectedIndexChanged(object sender, EventArgs e)
        {
           
        }

        private void Edit_Click(object sender, EventArgs e)
        {

        }

        private void txtProductCode_TextChanged(object sender, EventArgs e)
        {
          
        }

        private void txtProductCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("ProductCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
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

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void txtProductCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ProductCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void txtProductCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProductCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                else
                {
                    MessageBox.Show("Location Should not be Empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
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

        private void GrdRetToStore_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            for (int i = 0; i < GrdRetToStore.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[i].Cells[5].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[i].Cells[6].Value)))
                {

                    if (Convert.ToDouble(GrdRetToStore.Rows[i].Cells[6].Value) > Convert.ToDouble(GrdRetToStore.Rows[i].Cells[5].Value))
                    {
                        MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
                        GrdRetToStore.Rows[i].Cells[6].Value = "0.0";
                    }

                }
            }
            if (GrdRetToStore.CurrentCell.ColumnIndex == 5 || GrdRetToStore.CurrentCell.ColumnIndex == 6)
            {
                if (Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value) != "")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[GrdRetToStore.CurrentRow.Index].Cells[6].Value)))
                    {
                        if (Convert.ToDouble(GrdRetToStore.Rows[GrdRetToStore.CurrentRow.Index].Cells[6].Value) > 0)
                        {
                            CheckStockQtyItemWise(GrdRetToStore.CurrentRow.Index);
                        }
                    }
                }
            }
        }

        private void GrdRetToStore_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            for (int i = 0; i < GrdRetToStore.Rows.Count - 1; i++)
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[i].Cells[5].Value)) && !string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[i].Cells[6].Value)))
                {

                    if (Convert.ToDouble(GrdRetToStore.Rows[i].Cells[6].Value) > Convert.ToDouble(GrdRetToStore.Rows[i].Cells[5].Value))
                    {
                        MessageBox.Show("Return qty Should Not be greater than Stock Qty", SW.strCompanyName);
                        GrdRetToStore.Rows[i].Cells[6].Value = "0.0";
                    }

                }
            }
            if (GrdRetToStore.CurrentCell.ColumnIndex == 5 || GrdRetToStore.CurrentCell.ColumnIndex == 6)
            {
                if (Convert.ToString(GrdRetToStore.CurrentRow.Cells[0].Value) != "")
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdRetToStore.Rows[GrdRetToStore.CurrentRow.Index].Cells[6].Value)))
                    {
                        if (Convert.ToDouble(GrdRetToStore.Rows[GrdRetToStore.CurrentRow.Index].Cells[6].Value) > 0)
                        {
                            CheckStockQtyItemWise(GrdRetToStore.CurrentRow.Index);
                        }
                    }
                }
            }
        }

        private void CheckStockQtyItemWise(int Rowno)
        {
            String JobCardNo, ItemCode, InspNo, PndQty,batchno;
            Double OldQty = 0, IssueQty = 0, StkQty = 0, TotQty = 0;

            JobCardNo = Convert.ToString(GrdRetToStore.Rows[Rowno].Cells[1].Value);
            InspNo = Convert.ToString(GrdRetToStore.Rows[Rowno].Cells[0].Value);
            ItemCode = Convert.ToString(GrdRetToStore.Rows[Rowno].Cells[2].Value);
            IssueQty = Convert.ToDouble(GrdRetToStore.Rows[Rowno].Cells[6].Value);
            batchno = Convert.ToString(GrdRetToStore.Rows[Rowno].Cells[9].Value);


            if (IssueQty > 0)
            {

                DataTable DTStk = new DataTable();
                DataTable DtStkOld = new DataTable();

                PndQty = SW.SWGet_NameFour("Quantity", "ViwFinalInspStorePnd", "InspNo", InspNo, "JobCardNo", JobCardNo, "ItemCode", ItemCode, "BatchNo", batchno);
                if (PndQty == "")
                {
                    PndQty = "0.00";
                }

                StkQty = Convert.ToDouble(PndQty);
                if (StrAction == "Update")
                {
                    DtStkOld = BL.SelectRetToStores("OldQty", TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text, "", "", InspNo, JobCardNo, ItemCode, batchno, "");
                    if (DtStkOld.Rows.Count > 0)
                    {
                        if (DtStkOld.Rows[0]["ReturnQty"] == DBNull.Value)
                        {
                            OldQty = 0;
                        }
                        else
                        {
                            OldQty = Convert.ToDouble(DtStkOld.Rows[0]["ReturnQty"]);
                        }
                    }
                }
                TotQty = (StkQty + OldQty);
                if (IssueQty > TotQty)
                {
                    MessageBox.Show("Available Stock in Row No:" + (Rowno + 1) + " is " + TotQty, SW.strCompanyName);
                    GrdRetToStore.Rows[Rowno].Cells[6].Value = "0.00";
                    return;
                }
            }
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void BtnListpo_Click(object sender, EventArgs e)
        {
            PnlPoselect.Visible = true;
            PnlPoselect.BringToFront();
            GrpPoSelect.Visible = true;
            GrpPoSelect.BringToFront();
            GrdPoItem.Visible = true;
            GrdPoItem.BringToFront();
            GrdPoItem.Rows.Count = 1;
            GrdPoItem.Rows.Count = 2;
            DataTable podt = new DataTable();
            podt = BL.SelectRetToStores("PendingList", TxtSEntNo.Text, MdlAuto.StrAccYear, TxtLocationCode.Text, CmbSType.Text, TxtSJobCard.Text, txtProductCode.Text, TxtFrom.Text, TxtTo.Text);

            if (podt.Rows.Count > 0)
            {
                for (int i = 0; i < podt.Rows.Count; i++)
                {
                    GrdPoItem.Rows.Add();
                    GrdPoItem[i + 1, 1] = podt.Rows[i]["InspNo"].ToString();
                    GrdPoItem[i + 1, 2] = podt.Rows[i]["Jobcardno"].ToString();
                    GrdPoItem[i + 1, 3] = podt.Rows[i]["ItemCode"].ToString();
                    GrdPoItem[i + 1, 4] = podt.Rows[i]["CustomerPartNo"].ToString();
                    GrdPoItem[i + 1, 5] = podt.Rows[i]["Itemname"].ToString();
                    GrdPoItem[i + 1, 6] = podt.Rows[i]["Quantity"].ToString();
                    GrdPoItem[i + 1, 7] = podt.Rows[i]["Uom"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(GrdPoItem);
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                PnlPoselect.Visible = false;
                PnlPoselect.SendToBack();
                GrpPoSelect.Visible = false;
                GrpPoSelect.SendToBack();
                GrdPoItem.Visible = false;
                GrdPoItem.SendToBack();
                TxtPoNo.Clear();
                GrdRetToStore.Rows.Clear();
                DataTable dt = new DataTable();
                DataTable DtItem = new DataTable();
                DataRow DRow = null;
                dt.Columns.Add(new DataColumn("InspNo", typeof(string)));
                dt.Columns.Add(new DataColumn("Jobcardno", typeof(string)));
                dt.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                dt.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
                dt.Columns.Add(new DataColumn("ItemName", typeof(string)));
                dt.Columns.Add(new DataColumn("Quantity", typeof(string)));
                dt.Columns.Add(new DataColumn("Uom", typeof(string)));
                for (int i = 1; i < GrdPoItem.Rows.Count; i++)
                {
                    if (Convert.ToBoolean(GrdPoItem[i, 8]) == true)
                    {
                        if (Convert.ToString(GrdPoItem[i, 1]) != "")
                        {
                            DRow = dt.NewRow();
                            DRow["InspNo"] = Convert.ToString(GrdPoItem[i, 1]);
                            DRow["Jobcardno"] = Convert.ToString(GrdPoItem[i, 2]);
                            DRow["ItemCode"] = Convert.ToString(GrdPoItem[i, 3]);
                            DRow["CustomerPartNo"] = Convert.ToString(GrdPoItem[i, 4]);
                            DRow["ItemName"] = Convert.ToString(GrdPoItem[i, 5]);
                            DRow["Quantity"] = Convert.ToString(GrdPoItem[i, 6]);
                            DRow["Uom"] = Convert.ToString(GrdPoItem[i, 7]);
                            dt.Rows.Add(DRow);
                            DtItem = dt;
                        }
                    }
                }

                if (DtItem.Rows.Count > 0)
                {
                    for (int i = 0; i < DtItem.Rows.Count; i++)
                    {
                        GrdRetToStore.Rows.Add();
                        GrdRetToStore.Rows[i].Cells[0].Value = DtItem.Rows[i]["InspNo"].ToString();
                        GrdRetToStore.Rows[i].Cells[1].Value = DtItem.Rows[i]["Jobcardno"].ToString();
                        GrdRetToStore.Rows[i].Cells[2].Value = DtItem.Rows[i]["ItemCode"].ToString();
                        GrdRetToStore.Rows[i].Cells[3].Value = DtItem.Rows[i]["CustomerPartNo"].ToString();
                        GrdRetToStore.Rows[i].Cells[4].Value = DtItem.Rows[i]["ItemName"].ToString();
                        GrdRetToStore.Rows[i].Cells[5].Value = DtItem.Rows[i]["Quantity"].ToString();
                        //GrdRetToStore.Rows[i].Cells[7].Value = DtItem.Rows[i]["Uom"].ToString();
                    }
                }
                SW.SWRowHeaderNo(GrdRetToStore);

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkSelAll_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                if (ChkSelAll.Checked == true)
                {
                    int i = 0;
                    int grdcount = GrdPoItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        GrdPoItem[i + 1, 8] = true;
                        i++;
                    }
                }
                else
                {
                    int i = 0;
                    int grdcount = GrdPoItem.Rows.Count - 2;
                    while (grdcount > i)
                    {
                        GrdPoItem[i + 1, 8] = false;
                        i++;
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("InspNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("InspNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RetStore");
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

        private void TxtPoNo_Leave(object sender, EventArgs e)
        {

            try
            {
                String PoNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < GrdPoItem.Rows.Count - 1; i++)
                {
                    PoNo = Convert.ToString(GrdPoItem[i + 1, 1]);
                    if ((PoNo).ToUpper() == (TxtPoNo.Text).ToUpper())
                    {
                        GrdPoItem.Select(i + 1, 1);
                        count = count + 1;
                        return;
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                String PoNo, Partno1, OrderNo;
                int count = 0;
                for (int i = 0; i < GrdPoItem.Rows.Count - 1; i++)
                {
                    PoNo = Convert.ToString(GrdPoItem[i + 1, 1]);
                    if ((PoNo).ToUpper() == (TxtPoNo.Text).ToUpper())
                    {
                        GrdPoItem.Select(i + 1, 1);
                        count = count + 1;
                        CellStyle cs = GrdPoItem.Styles.Add("First");
                        cs.BackColor = Color.LightGreen;
                        GrdPoItem[i + 1, 8] = true;
                        GrdPoItem.SetCellStyle(i + 1, 1, cs);
                        GrdPoItem.SetCellStyle(i + 1, 2, cs);
                        GrdPoItem.SetCellStyle(i + 1, 3, cs);
                        GrdPoItem.SetCellStyle(i + 1, 4, cs);
                        GrdPoItem.SetCellStyle(i + 1, 5, cs);
                        GrdPoItem.SetCellStyle(i + 1, 6, cs);
                        GrdPoItem.SetCellStyle(i + 1, 7, cs);
                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
         
    }
}
