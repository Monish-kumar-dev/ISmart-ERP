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
    public partial class FrmProductionProcess : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        DataTable DtData2 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtData8 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        DataRow DRowSl;
        DataRow DRow4;
        DataRow DRow5;
        DataRow DRow6;
        DataRow DRow7;
        DataRow DRow8;
        int _intIncNo;


        public FrmProductionProcess()
        {
            InitializeComponent();
        }

        private void FrmReturnToStore_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);

                SW.SWGridColor(GrdProdRej);
                SW.SWRowHeaderNo(GrdProdRej);

                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);

                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }


                TxtFrom1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo1.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo1.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }


                DtData4.Columns.Add(new DataColumn("TransNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("JobcrdNo", typeof(String)));
                DtData4.Columns.Add(new DataColumn("ReturnItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Qty", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SlNo", typeof(int)));





                DtData6.Columns.Add(new DataColumn("EntryNo", typeof(String)));
                DtData6.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
                DtData6.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData6.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ReworkCode", typeof(String)));
                DtData6.Columns.Add(new DataColumn("ReworkQty", typeof(String)));
                DtData6.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData6.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
                DtData6.Columns.Add(new DataColumn("BinNo", typeof(String)));
                DtData6.Columns.Add(new DataColumn("ProductionNo", typeof(String)));
                DtData6.Columns.Add(new DataColumn("InspectionType", typeof(String)));





                DtData7.Columns.Add(new DataColumn("EntryNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("ReworkCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("ReworkQty", typeof(String)));
                DtData7.Columns.Add(new DataColumn("SINo", typeof(int)));


                DtData8.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData8.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData8.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData8.Columns.Add(new DataColumn("ToolLife", typeof(string)));
                DtData8.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData8.Columns.Add(new DataColumn("RowNo", typeof(int)));

                SW.SetFunctionalrights("Production", "Production Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                CodeGen();
                TxtInspBy.Text = MdlAuto.StrUserName;


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerQty()
        {

            bool LotValue = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {

                for (int i = 0; i < GrdProdRej.Rows.Count - 1; i++)
                {
                    Double a = Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value);
                    if (a > 0)
                    {
                        if (ChkInnerQtyLinq(Convert.ToString(GrdProdRej.Rows[i].Cells[4].Value), Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value), LotValue) == false)
                        {
                            GrdProdRej.Rows[i].Selected = true;
                            return false;
                        }
                    }
                    Double b = Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value);
                    if (b > 0)
                    {
                        if (ChkInnerQtyLinq1(Convert.ToString(GrdProdRej.Rows[i].Cells[4].Value), Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value), LotValue) == false)
                        {
                            GrdProdRej.Rows[i].Selected = true;
                            return false;
                        }
                    }
                    //if (b > 0)
                    //{
                    //    if (ChkInnerQtyLinq2(Convert.ToString(GrdProdRej.Rows[i].Cells[4].Value), Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value), LotValue) == false)
                    //    {
                    //        GrdProdRej.Rows[i].Selected = true;
                    //        return false;
                    //    }
                    //}
                }


                DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return LotValue;
        }
        private bool ChkInnerQtyLinq1(string Itemcode, double LotQty, bool LotValue)
        {
            var Results = from row in DtData6.AsEnumerable()
                          where ((row.Field<string>("ItemCode") == Itemcode))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                for (int j = 0; j < GrdProdRej.Rows.Count - 1; j++)
                {

                    double sumObject;
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[19].Value);
                    for (int i = 0; i < GrdItemMap.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdItemMap.Rows[i].Cells[3].Value);
                        a = a + count;
                    }
                    sumObject = a;

                    if (VntQty != sumObject)
                    {
                        MessageBox.Show("Rework Qty is Mismatched in Item Code : " + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        LotValue = false;
                        return false;
                    }
                }
            }
            else
            {
                MessageBox.Show("Rework Reason is Missing For This Item Row :" + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                LotValue = false;
                return false;
            }
            return LotValue;
        }
        private bool ChkInnerQtyLinq2(string Itemcode, double LotQty, bool LotValue)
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
                for (int j = 0; j < GrdProdRej.Rows.Count - 1; j++)
                {

                    double sumObject;
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[15].Value);
                    for (int i = 0; i < GrdIemMap.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdIemMap.Rows[i].Cells[1].Value);
                        a = a + count;
                    }
                    sumObject = a;

                    if (VntQty != sumObject)
                    {
                        MessageBox.Show("ItemMap Qty is Mismatched in Item Code : " + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        LotValue = false;
                        return false;
                    }
                }
            }
            else
            {
                MessageBox.Show("Rework ItemMap is Missing For This Item Row :" + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                LotValue = false;
                return false;
            }
            return LotValue;
        }
        private bool ChkInnerQtyLinq(string Itemcode, double LotQty, bool LotValue)
        {
            var Results = from row in DtData4.AsEnumerable()
                          where ((row.Field<string>("ItemCode") == Itemcode))
                          select row;
            DataTable Found = new DataTable();
            if (Results.Any())
            {
                Found = Results.CopyToDataTable();
            }

            if (Found.Rows.Count > 0)
            {
                for (int j = 0; j < GrdProdRej.Rows.Count - 1; j++)
                {

                    double sumObject;
                    Double count = 0.0, a = 0.0;
                    Double VntQty;
                    VntQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[17].Value);
                    for (int i = 0; i < GrdRej.Rows.Count - 1; i++)
                    {
                        count = Convert.ToDouble(GrdRej.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                    sumObject = a;

                    if (VntQty != sumObject)
                    {
                        MessageBox.Show("Rej Qty is Mismatched in Item Code : " + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                        LotValue = false;
                        return false;
                    }
                }
            }
            else
            {
                MessageBox.Show("Rejected Reason is Missing For This Item Row :" + Itemcode + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                LotValue = false;
                return false;
            }
            return LotValue;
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
                            string sql = "select a.ProductionNo,a.ProductionDate,a.JobCardNo,a.PartNo,a.PartName,a.CustomerPartNo,a.BarCode from ViwFGProcessRejection a where a.LocationCode='" + TxtLocationCode.Text + "' and a.ProductionDate Between  Convert(datetime,'" + TxtFrom1.Text + "',103) and Convert(datetime,'" + TxtTo1.Text + "',103) ";
                            SW.SWComSearch(sql, "Product", "a.ProductionNo", "a.ProductionDate", this, "where", "Production No", "Production Date", "Desc", "a.JobCardNo", "JobCard No", "a.PartNo", "Part No", "a.PartName", "Part Name", "a.CustomerPartNo", "Customer Part No", "a.BarCode", "Bin No", "", 0, "");
                        }
                        else if (CboProductType.Text == "Sub Assembly")
                        {
                            string sql = "select a.ProductionNo,a.ProductionDate,a.JobCardNo,a.PartNo,a.PartName,a.CustomerPartNo,a.BarCode from ViwLooseProcessRejection a where  a.LocationCode='" + TxtLocationCode.Text + "' and a.ProductionDate Between  Convert(datetime,'" + TxtFrom1.Text + "',103) and Convert(datetime,'" + TxtTo1.Text + "',103) ";
                            SW.SWComSearch(sql, "Product", "a.ProductionNo", "a.ProductionDate", this, "where", "Production No", "Production Date", "Desc", "a.JobCardNo", "JobCard No", "a.PartNo", "Part No", "a.PartName", "Part Name", "a.CustomerPartNo", "Customer Part No", "a.BarCode", "Bin No", "", 0, "");

                        }
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCarNo":
                        String StrSql1 = "select distinct a.JobcardNo ,a.JobCardQty,b.itemCode,b.ItemName,b.CustomerPartNo,c.Shift from ViwJobCard a, DailyProductionDt b,dailyproductionhd c  where a.JobCardNo=b.JobcardNo and b.EntryNo=c.EntryNo and c.AccYear='" + MdlAuto.StrAccYear + "'";
                        SW.SWComSearch(StrSql1, "JobCarNo", "A.JobcardNo", "a.JobCardQty", this, "where", "Jobcard No", "JobCard Qty", "ASC", "b.itemCode", "ItemCode", "b.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "c.Shift", "Shift", "", "", "", 0, "");
                        break;

                    case "MainItemCode":
                        String StrSql2 = "select distinct ItemCode,ItemName,CustomerPartNo from  DailyProductionDt b where JobcardNo='" + TxtJobcardNo.Text + "'";
                        SW.SWComSearch(StrSql2, "MainItemCode", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "CustomerPartNo", "CustomerPart No", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "ReworkCode1":
                        SW.SWComSearch("select ItemCode,ReworkCode from Tbl_ReworkItemHd where ItemCode='" + TxtItemPartCode.Text + "'", "ReworkCode1", "ItemCode", "ReworkCode", this, "where", "Item Code", "Rework Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RetStores":

                        String str = "select distinct TransNo,TransDt from Tbl_QuoationHd where 1=1 ";

                        if (TxtSLocCode.Text != "")
                        {
                            str = str + "and" + " " + "LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        /*if (txtProductCode.Text != "")
                        {
                            str = str + "and" + " " + "b.ItemCode=" + "'" + txtProductCode.Text + "'";
                        }
                        if (TxtSJobCard.Text != "")
                        {
                            str = str + "and" + " " + "b.JobCardNo=" + "'" + TxtSJobCard.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            str = str + "and" + " " + "a.ItemType=" + "'" + CmbType.Text + "'";
                        }*/

                        SW.SWComSearch(str, "RetStores", "TransNo", "TransDt", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;



                    case "SLocation":
                        string sqlLocation = " select distinct a.locationCode,b.LocationName from Tbl_QuoationHd a, Tbl_Location b where a.LocationCode=b.LocationCode";
                        SW.SWComSearch(sqlLocation, "SLocation", "a.locationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Reason":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "Reason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ReworkReason":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "ReworkReason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReworkCode":
                        SW.SWComSearch("select DISTINCT ReasonCode,ReasonName  from Tbl_Reason where ReasonType='Quality'", "ReworkReason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SJobCard":
                        String Jstr = "select b.JobCardNo from Tbl_ProdRejDt b,Tbl_ProdRejHd a where a.EntryNo=b.EntryNo and a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and a.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtSLocCode.Text != "")
                        {
                            Jstr = Jstr + "and" + " " + "a.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        if (txtProductCode.Text != "")
                        {
                            Jstr = Jstr + "and" + " " + "b.ItemCode=" + "'" + txtProductCode.Text + "'";
                        }
                        if (TxtSEntNo.Text != "")
                        {
                            Jstr = Jstr + "and" + " " + "a.EntryNo=" + "'" + TxtSEntNo.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            Jstr = Jstr + "and" + " " + "a.ItemType=" + "'" + CmbType.Text + "'";
                        }
                        SW.SWComSearch(Jstr, "SJobCard", "b.JobCardNo", "", this, "where", "JobCardNo", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        break;



                    case "ProductCode":
                        String Pstr = "select  distinct a.ItemCode,b.ItemName,b.CustomerPartNo from Tbl_ProdRejDt a,Tbl_ItemHD b,Tbl_ProdRejHd c where c.EntryNo=a.EntryNo and a.ItemCode=b.ItemCode and c.AccYear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and c.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        if (TxtSLocCode.Text != "")
                        {
                            Pstr = Pstr + "and" + " " + "c.LocationCode=" + "'" + TxtSLocCode.Text + "'";
                        }
                        if (TxtSEntNo.Text != "")
                        {
                            Pstr = Pstr + "and" + " " + "c.EntryNo=" + "'" + TxtSEntNo.Text + "'";
                        }
                        if (TxtSJobCard.Text != "")
                        {
                            Pstr = Pstr + "and" + " " + "a.JobCardNo=" + "'" + TxtSJobCard.Text + "'";
                        }
                        if (CmbType.Text != "")
                        {
                            Pstr = Pstr + "and" + " " + "c.ItemType=" + "'" + CmbType.Text + "'";
                        }
                        SW.SWComSearch(Pstr, "ProductCode", "a.ItemCode", "b.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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

        public void DisplayProductionHeaderTable(string ProductionNo)
        {
            if (TxtLocationCode.Text != "")
            {
                //GrdProdRej.Rows.Clear();
                //if (CboProductType.Text == "FG")
                //{
                DataSet DS = new DataSet();
                DS = BL.SelectQuoationApproval("", "", "SelectHd", "", "", TxtSEntNo.Text);
                int row = DS.Tables[0].Rows.Count;
                int J = GrdProdRej.Rows.Count - 1;
                if (row > 0)
                {
                    if (SW.SWGridCheckReapted(GrdProdRej, FrmView.listvar, 0))
                    {

                        for (int i = 0; i < row; i++)
                        {
                            GrdProdRej.Rows.Add();
                            GrdProdRej.Rows[J].Cells[0].Value = DS.Tables[0].Rows[i]["TransNo"].ToString();
                            GrdProdRej.Rows[J].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
                            GrdProdRej.Rows[J].Cells[2].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();

                            GrdProdRej.Rows[J].Cells[3].Value = DS.Tables[0].Rows[i]["BarCode"].ToString();
                            GrdProdRej.Rows[J].Cells[4].Value = DS.Tables[0].Rows[i]["PartNo"].ToString();
                            GrdProdRej.Rows[J].Cells[5].Value = DS.Tables[0].Rows[i]["PartName"].ToString();
                            GrdProdRej.Rows[J].Cells[6].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                            GrdProdRej.Rows[J].Cells[7].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                            GrdProdRej.Rows[J].Cells[8].Value = DS.Tables[0].Rows[i]["ProdQty"].ToString();
                            GrdProdRej.Rows[J].Cells[9].Value = DS.Tables[0].Rows[i]["AccQty"].ToString();
                            GrdProdRej.Rows[J].Cells[10].Value = DS.Tables[0].Rows[i]["BinRejQty"].ToString();
                            GrdProdRej.Rows[J].Cells[15].Value = DS.Tables[0].Rows[i]["BinRejQty"].ToString();
                            J++;
                        }
                    }
                    //else
                    //{

                    //   MessageBox.Show("This  Production No Already Exist", SW.strCompanyName);

                    //}
                }
                //}

            }
            else
            {
                MessageBox.Show("Select Location Code", SW.strCompanyName);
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
                        GrdProdRej.Focus();
                        break;

                    case "JobCarNo":
                        TxtJobcardNo.Text = FrmView.listvar;
                        TxtJobCardQty.Text = FrmView.ListSubVar;
                        TxtItemCode.Text = FrmView.ListSubVar1;
                        TxtItemName.Text = FrmView.ListSubVar2;
                        TxtShift.Text = FrmView.ListSubVar4;
                        FillData();
                        // CboProductType.Text = "FG";
                        // CodeGen();
                        //GrdProdRej.Focus();
                        break;

                    case "MainItemCode":
                        TxtItemCode.Text = FrmView.listvar;
                        TxtItemName.Text = FrmView.ListSubVar;
                        FillData();
                        // CboProductType.Text = "FG";
                        // CodeGen();
                        //GrdProdRej.Focus();
                        break;
                    case "Reason":
                        int RowCount;
                        if (SW.SWGridCheckReaptedTwo(GrdRej, FrmView.listvar, FrmView.ListSubVar, 0, 1))
                        {
                            GrdRej.Rows.Add();
                            RowCount = GrdRej.RowCount;
                            GrdRej.Rows[RowCount - 2].Cells[0].Value = FrmView.listvar;
                            GrdRej.Rows[RowCount - 2].Cells[1].Value = FrmView.ListSubVar;
                            GrdRej.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRej.CurrentCell = GrdRej.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Code Already Exists", SW.strCompanyName);
                        }
                        break;
                    case "ReworkCode1":
                        if (SW.SWGridCheckReapted(GrdIemMap, FrmView.ListSubVar, 0))
                        {
                            GrdIemMap.Rows.Add();
                            RowCount = GrdIemMap.RowCount;
                            GrdIemMap.Rows[RowCount - 2].Cells[0].Value = FrmView.ListSubVar;
                            GrdIemMap.Rows[RowCount - 2].Cells[1].Selected = true;
                            GrdIemMap.CurrentCell = GrdIemMap.Rows[RowCount - 2].Cells[1];
                        }
                        else
                        {
                            MessageBox.Show("Rework Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "ReworkReason":
                        RowCount = GrdItemMap.RowCount;
                        if ((GrdItemMap.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdItemMap, FrmView.listvar, 1))
                            {
                                RowCount = GrdItemMap.RowCount;
                                GrdItemMap.Rows.Add();
                                GrdItemMap.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdItemMap.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdItemMap.Rows[RowCount - 1].Cells[2].Selected = true;
                                GrdItemMap.CurrentCell = GrdItemMap.Rows[RowCount - 1].Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Rework Reason Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdItemMap, FrmView.listvar, 1))
                            {
                                GrdItemMap.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdItemMap.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdItemMap.CurrentRow.Cells[2].Selected = true;
                                GrdItemMap.CurrentCell = GrdItemMap.CurrentRow.Cells[2];
                            }
                            else
                            {
                                MessageBox.Show("Rework Reason Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "ReworkCode":
                        if (SW.SWGridCheckReapted(GrdItemMap, FrmView.ListSubVar, 0))
                        {
                            GrdItemMap.Rows.Add();
                            RowCount = GrdItemMap.RowCount;
                            GrdItemMap.Rows[RowCount - 2].Cells[0].Value = FrmView.ListSubVar;
                            GrdItemMap.Rows[RowCount - 2].Cells[3].Selected = true;
                            GrdItemMap.CurrentCell = GrdItemMap.Rows[RowCount - 2].Cells[3];
                        }
                        else
                        {
                            MessageBox.Show("Rework Code Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "SJobCard":

                        TxtSJobCard.Text = FrmView.listvar;

                        break;

                    case "ProductCode":
                        txtProductCode.Text = FrmView.listvar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "RetStores":
                        TxtSEntNo.Text = FrmView.listvar;
                        break;

                    case "Product":
                        DisplayProductionHeaderTable(FrmView.listvar);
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

        public void FillData()
        {
            try
            {
                if (TxtLocationCode.Text != "")
                {
                    GrdProdRej.Rows.Clear();

                    DataSet DS = new DataSet();
                    DS = BL.SelectQuoationApproval("", "", "Selectdata", TxtJobcardNo.Text, TxtItemCode.Text, "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdProdRej.Rows.Add();
                            GrdProdRej.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                            GrdProdRej.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["Date"]).ToString("dd/MM/yyyy");
                            GrdProdRej.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                            GrdProdRej.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                            GrdProdRej.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                            GrdProdRej.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["ProductionQty"].ToString();
                            //GrdProdRej.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["ActualQty"].ToString();
                            //GrdProdRej.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["RejectQty"].ToString();
                            GrdProdRej.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["MachineCode"].ToString();
                            GrdProdRej.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();
                            GrdProdRej.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["OpNo"].ToString();
                            GrdProdRej.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["OperatorCode"].ToString();
                            GrdProdRej.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["OperatorName"].ToString();
                            GrdProdRej.Rows[i].Cells[15].Value = SW.SWGet_Name("StartTime", "DailyProductionDt", "EntryNo", DS.Tables[0].Rows[i]["EntryNo"].ToString());
                            GrdProdRej.Rows[i].Cells[16].Value = SW.SWGet_Name("EndTime", "DailyProductionDt", "EntryNo", DS.Tables[0].Rows[i]["EntryNo"].ToString());
                            GrdProdRej.Rows[i].Cells[17].Value = SW.SWGet_Name("Total", "DailyProductionDt", "EntryNo", DS.Tables[0].Rows[i]["EntryNo"].ToString());
                        }
                    }
                    else
                    {
                        MessageBox.Show("No Records Found", SW.strCompanyName);
                    }

                }
                else
                {
                    MessageBox.Show("Select Location Code", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FrmReturnToStore_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Production Process");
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
             
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + "/" + TxtEntNo.Text + "/" + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("TransNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDate", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            //DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReturnItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ReturnItemName", typeof(string)));
            //DtData.Columns.Add(new DataColumn("CustomerPartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProdQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("AcceptedQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("RejectedQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MachineName", typeof(string)));
            DtData.Columns.Add(new DataColumn("OpNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperatorCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("OperatorName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("StartTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("EndTime", typeof(string)));
            DtData.Columns.Add(new DataColumn("ProdHours", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(string)));


            for (int i = 0; i < GrdProdRej.Rows.Count - 1; i++)
            {
                if (Convert.ToDouble(GrdProdRej.Rows[i].Cells[6].Value) != 0)
                {
                    DRow = DtData.NewRow();
                    DRow["TransNo"] = Convert.ToString(com);
                    DRow["EntryNo"] = Convert.ToString(GrdProdRej.Rows[i].Cells[0].Value);
                    DRow["EntryDate"] = Convert.ToString(GrdProdRej.Rows[i].Cells[1].Value);
                    DRow["JobCardNo"] = Convert.ToString(GrdProdRej.Rows[i].Cells[2].Value);
                    //DRow["ItemCode"] = Convert.ToString(GrdProdRej.Rows[i].Cells[3].Value);
                    DRow["ReturnItemCode"] = Convert.ToString(GrdProdRej.Rows[i].Cells[3].Value);
                    DRow["ReturnItemName"] = Convert.ToString(GrdProdRej.Rows[i].Cells[4].Value);
                    //  DRow["CustomerPartNo"] = Convert.ToString(GrdProdRej.Rows[i].Cells[6].Value);
                    DRow["ProdQty"] = Convert.ToString(GrdProdRej.Rows[i].Cells[5].Value);
                    DRow["AcceptedQty"] = Convert.ToDouble(GrdProdRej.Rows[i].Cells[6].Value);
                    DRow["RejectedQty"] = Convert.ToDouble(GrdProdRej.Rows[i].Cells[7].Value);
                    DRow["MachineCode"] = Convert.ToString(GrdProdRej.Rows[i].Cells[9].Value);
                    DRow["MachineName"] = Convert.ToString(GrdProdRej.Rows[i].Cells[10].Value);
                    DRow["OpNo"] = Convert.ToString(GrdProdRej.Rows[i].Cells[11].Value);
                    DRow["OperatorCode"] = Convert.ToString(GrdProdRej.Rows[i].Cells[12].Value);
                    DRow["OperatorName"] = Convert.ToString(GrdProdRej.Rows[i].Cells[13].Value);
                    DRow["Remarks"] = Convert.ToString(GrdProdRej.Rows[i].Cells[14].Value);
                    DRow["StartTime"] = Convert.ToString(GrdProdRej.Rows[i].Cells[15].Value);
                    DRow["EndTime"] = Convert.ToString(GrdProdRej.Rows[i].Cells[16].Value);
                    DRow["ProdHours"] = Convert.ToString(GrdProdRej.Rows[i].Cells[17].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

            }
            DtAllocate4 = DtData4;
            DtAllocate8 = DtData8;
            DtInsert = BL.QuoationApproval(TxtLocationCode.Text, com.ToString(), TxtEntDate.Text, MdlAuto.StrAccYear, FlagType,
            SWOT_MFG.MdlAuto.StrUserName, DtAllocate, _intIncNo, DtAllocate4, TxtJobcardNo.Text, TxtItemCode.Text, TxtJobCardQty.Text, TxtShift.Text, DtAllocate8);
            ErrorResult = BL.checkErrorinDatatable(DtInsert);

            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Entry No" + " " + Convert.ToString(TxtEntNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData2.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Production", "Production Process");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                GrdProdRej.Rows.Clear();
                GrdRej.Rows.Clear();
                GrdItemMap.Rows.Clear();
                DtData.Rows.Clear();
                DtData4.Rows.Clear();
                DtData6.Rows.Clear();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
                TxtInspBy.Text = MdlAuto.StrUserName;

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
                    _intIncNo = SW.SWGetMaxCode("Tbl_PrdEntHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                    String TmpInc = Convert.ToString(string.Format("{0:D4}", _intIncNo));
                    TxtEntNo.Text = TmpInc;
                    DateTime Year = DateTime.Now;
                    TxtAccYear.Text = MdlAuto.StrAccYear;
                    TxtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");

                }
            }
        }

        private void CodeGenNew()
        {
            /* if (BtnSubmitNew.Text == "&Submit")
             {
                 if (TxtLocationCode.Text != "")
                 {
                     DataTable DtInc = new DataTable();
                     DtInc = BL.SelectProdRejection("MaxIncNo", "",TxtAccYear.Text,TxtLocationCode.Text, "", "", "", "");
                     if (DtInc.Rows.Count > 0)
                     {
                         int inc = Convert.ToInt32(DtInc.Rows[0]["IncNo"]);
                         if (inc == 0)
                         {
                             TxtEntNo.Text = "RJ0001";
                         }
                         else
                         {
                             TxtEntNo.Text = "RJ" + Convert.ToString(String.Format("{0:D4}", inc + 1));
                         }
                     }
                    
                 }
             }*/
        }
        private void FillGrid()
        {

            GrdType.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectQuoationApproval("", "", "FillGrid", "", "", TxtSEntNo.Text);

            int row = DS.Tables[0].Rows.Count;
            int J = GrdType.Rows.Count - 1;
            if (row > 0)
            {

                for (int i = 0; i < row; i++)
                {
                    GrdType.Rows.Add();
                    GrdType.Rows[J].Cells[0].Value = DS.Tables[0].Rows[i]["TransNo"].ToString();
                    GrdType.Rows[J].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
                    J++;
                }
            }


        }


        private void FillGrid1()
        {

             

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
            SW.SetFunctionalrights("Production", "Production Process");
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                SW.SWCntrlsClear(this);
                GrdProdRej.Rows.Clear();
                DtData2.Rows.Clear();
                GrdItemMap.Rows.Clear();
                GrdRej.Rows.Clear();
                DtData4.Rows.Clear();
                GrdTool.Rows.Clear();
                DtData6.Rows.Clear();
                BtnSubmitNew.Text = "&Submit";
                StrAction = "Save";
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtFrom1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo1.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo1.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
                TxtLocationCode.Focus();
                CboProductType.Text = "FG";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                CodeGen();
                TxtInspBy.Text = MdlAuto.StrUserName;
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    GrdType.Rows.Clear();
                    StrAction = "Save";
                    TxtSLocCode.Clear();
                    TxtSLocName.Clear();
                    TxtSJobCard.Clear();
                    TxtSEntNo.Clear();
                   /* TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    TxtFrom1.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo1.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo1.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo1.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }*/
                    FillGrid();
                    SW.SetFunctionalrights("Production", "Production Process");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtInspBy.Text = MdlAuto.StrUserName;
                    GrdProdRej.Rows.Clear();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //FillGrid1();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtlocationName);
                        CodeGen();
                        TxtInspBy.Text = MdlAuto.StrUserName;
                        GrdProdRej.Rows.Clear();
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

        public void DisplayDtTable(String EntryNo, String Type)
        {
            DataTable dtdisp = new DataTable();
            GrdProdRej.Rows.Clear();

            dtdisp = BL.SelectQuoationCheck("", "", "SelectDt", "", "", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
            if (dtdisp.Rows.Count > 0)
            {
                for (int i = 0; i < dtdisp.Rows.Count; i++)
                {
                    GrdProdRej.Rows.Add();
                    GrdProdRej.Rows[i].Cells[0].Value = dtdisp.Rows[i]["EntryNo"].ToString();
                    GrdProdRej.Rows[i].Cells[1].Value = Convert.ToDateTime(dtdisp.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdProdRej.Rows[i].Cells[2].Value = dtdisp.Rows[i]["JobCardNo"].ToString();
                    GrdProdRej.Rows[i].Cells[3].Value = dtdisp.Rows[i]["RetItemCode"].ToString();
                    GrdProdRej.Rows[i].Cells[4].Value = dtdisp.Rows[i]["RetItemName"].ToString();
                    GrdProdRej.Rows[i].Cells[5].Value = dtdisp.Rows[i]["ProductionQty"].ToString();
                    GrdProdRej.Rows[i].Cells[6].Value = dtdisp.Rows[i]["AcceptedQty"].ToString();
                    GrdProdRej.Rows[i].Cells[7].Value = dtdisp.Rows[i]["RejectedQty"].ToString();
                    GrdProdRej.Rows[i].Cells[9].Value = dtdisp.Rows[i]["MachineCode"].ToString();
                    GrdProdRej.Rows[i].Cells[10].Value = dtdisp.Rows[i]["MachineName"].ToString();
                    GrdProdRej.Rows[i].Cells[11].Value = dtdisp.Rows[i]["OpNo"].ToString();
                    GrdProdRej.Rows[i].Cells[12].Value = dtdisp.Rows[i]["OperatorCode"].ToString();
                    GrdProdRej.Rows[i].Cells[13].Value = dtdisp.Rows[i]["OperatorName"].ToString();
                    GrdProdRej.Rows[i].Cells[14].Value = dtdisp.Rows[i]["Remarks"].ToString();
                    
                }
            }

        }

        public void DisplayRejectionTable(String EntryNo, String Type)
        {
            DtData4 = BL.SelectQuoationCheck("", "", "SelectRejection", "", "", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));

        }
        public void DisplayReworkTable(String EntryNo, String Type)
        {
            //DtData6 = BL.SelectProdRejection("SelectRework", EntryNo, "", "", "", "", "", "");

        }
        public void DisplayReworkItemMap(String EntryNo, String Type)
        {
           // DtData7 = BL.SelectProdRejection("selectItemMap", EntryNo, "", "", "", "", "", "");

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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

        }

        private void BtnSubmitNew_Click(object sender, EventArgs e)
        {
            try
            {




                if (BtnSubmitNew.Text == "&Submit")
                {
                    StrAction = "Save";
                }
                else
                {

                    StrAction = "Update";

                }


                if (SW.ValidateForm(this))
                {

                    if (SW.SWGridValidate(GrdProdRej))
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
                TxtSEntNo.Clear();
                CmbType.SelectedIndex = -1;
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid();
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





        private void TxtEntDate_KeyPress(object sender, KeyPressEventArgs e)
        {


            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);
            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEntDate);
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

        private void CboProductType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CboProductType_SelectedValueChanged(object sender, EventArgs e)
        {
            //GrdProdRej.Rows.Clear();

            //if (CboProductType.Text == "FG")
            //{
            //    GrdProdRej.Columns[0].Visible = true;
            //}
            //else
            //{
            //    GrdProdRej.Columns[0].Visible = false;

            //}
        }


        private void InnerDataDelMainSl(DataTable DT1, string InspNo, string JobCardNo)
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

        }

        private void BtnSlOk_Click(object sender, EventArgs e)
        {


        }



        private void InnerDataDelRP5(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1]["EntryNo"].ToString() == InspectionNo) && (DtData5.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData5.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value)))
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

        private void BtnSlCancel_Click(object sender, EventArgs e)
        {

        }
        private void FillInnerGridMapItem(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdProdRej.CurrentRow.Cells[19].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData6")
                    {
                        GrdItemMap.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData6.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value) && DtData6.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[7].Value) && DtData6.Rows[inti]["BinNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value) && DtData6.Rows[inti]["ProductionNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value))
                            {
                                GrdItemMap.Rows.Add();
                                GrdItemMap.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReworkCode"].ToString();
                                GrdItemMap.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdItemMap.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdItemMap.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["ReworkQty"].ToString();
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
        private void InnerDataDelRP6(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1]["EntryNo"].ToString() == InspectionNo) && (DtData6.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData6.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value)))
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
        private void InnerDataDelRP4(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + "/" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1]["TransNo"].ToString() == InspectionNo) && (DtData4.Rows[j - 1]["JobcrdNo"].ToString() == jobcard) && (DtData4.Rows[j - 1]["ReturnItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value)))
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
        private void FillInnerGridScrap(DataTable DataTab, string st)
        {
            try
            {
                //if (Convert.ToString(GrdProdRej.CurrentRow.Cells[17].Value) != string.Empty)
                //{
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData4")
                    {
                        GrdRej.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            //if ((DtData4.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData4.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value) && DtData4.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[7].Value) && DtData4.Rows[inti]["BinNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value) && DtData4.Rows[inti]["ProductionNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value))
                            if ((DtData4.Rows[inti]["TransNo"].ToString() == TxtLocationCode.Text + "/" + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData4.Rows[inti]["ReturnItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value) && DtData4.Rows[inti]["JobcrdNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value))
                            {
                                GrdRej.Rows.Add();
                                GrdRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Qty"].ToString();
                                intr += 1;
                            }
                        }
                    }
               // }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool ChkInnerData(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdRej.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData4.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData4.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData4.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

        private void GrdRetToStore_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {


        }


        private void FillInnerGridSl(DataTable DataTab, string st, string JobCardNo, string PartCode)
        {

        }

        private void GrdRetToStore_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {

        }

        private void GrdRetToStore_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {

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
                    if (GrdType.CurrentCell.ColumnIndex == 2)
                    {
                        StrAction = "Update";
                        BtnSubmitNew.Text = "&Update";
                        SW.SetFunctionalrights("Production", "Production Process");
                        SW.SWFormButtonStatus(this, "Update");

                        string sp = Convert.ToString(GrdType.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntNo.Text = sps[1].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[2];
                        TxtEntDate.Text = Convert.ToDateTime(GrdType.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectHd");
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectDt");
                        DisplayRejectionTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "SelectRej");
                        DisplayTool(Convert.ToString(GrdType.CurrentRow.Cells[0].Value),"SelectTool");
                        tabControl1.SelectedTab = Add;
                        TxtLocationCode.Focus();
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Production", "Production Process");
                        SW.SWFormButtonStatus(this, "Delete");

                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }



                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            //String IncNo = SW.SWGet_Name("IncNo", "Tbl_ProdRejHd", "EntryNo", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
                            DeleteDtData = BL.SelectQuoationCheck("", "", "Delete", "", "", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));


                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("Entry No " + Convert.ToString(GrdType.CurrentRow.Cells[0].Value) + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSEntNo.Clear();
                                FillGrid();
                                TxtInspBy.Text = MdlAuto.StrUserName;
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

        }

        private void GrdRetToStore_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void GrdSerialNo_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {



        }


        //private bool ChkInnerQty()
        //{

        //    bool ChkQty = true;

        //    DataTable DTMain = new DataTable();
        //    DataRow DRow1;

        //    DTMain.Columns.Add(new DataColumn("InspNo", typeof(string)));
        //    DTMain.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
        //    DTMain.Columns.Add(new DataColumn("ReturnQty", typeof(double)));


        //    for (int i = 0; i < GrdProdRej.RowCount - 1; i++)
        //    {
        //        DRow1 = DTMain.NewRow();
        //        DRow1["InspNo"] = Convert.ToString(GrdProdRej.Rows[i].Cells[0].Value);
        //        DRow1["JobCardNo"] = Convert.ToString(GrdProdRej.Rows[i].Cells[1].Value);
        //        DRow1["ReturnQty"] = Convert.ToDouble(GrdProdRej.Rows[i].Cells[5].Value);
        //        DTMain.Rows.Add(DRow1);
        //    }

        //    DataSet DS = new DataSet();
        //    DS = BL.ChkRetStoreInnerQty("", DTMain, DtData2, "InnerChk");

        //    int row = DS.Tables[0].Rows.Count;
        //    if (row > 0)
        //    {
        //        if (Convert.ToString(DS.Tables[0].Rows[0]["Result"]) == "OK")
        //        {
        //            ChkQty = true;
        //        }
        //        else
        //        {
        //            MessageBox.Show("" + Convert.ToString(DS.Tables[0].Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //            ChkQty = false;
        //        }
        //    }
        //    DTMain.Rows.Clear();
        //    return ChkQty;
        //}

        private void CboProductType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //GrdProdRej.Rows.Clear();
            //if (CboProductType.Text == "FG")
            //{
            //    GrdProdRej.Columns[0].Visible = true;
            //}
            //else
            //{
            //    GrdProdRej.Columns[0].Visible = false;

            //}
        }

        private void TxtSLocName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
            try
            {

                if (TxtSLocName.Text == "")
                {
                    MessageBox.Show("Please Select the LocationCode !", SW.strCompanyName);
                    TxtSLocName.Focus();
                    return;
                }

                GrdType.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectQuoationApproval("", "", "BtnProcess", TxtSLocCode.Text, TxtSEntNo.Text, TxtSEntNo.Text);

                int row = DS.Tables[0].Rows.Count;
                int J = GrdType.Rows.Count - 1;
                if (row > 0)
                {

                    for (int i = 0; i < row; i++)
                    {
                        GrdType.Rows.Add();
                        GrdType.Rows[J].Cells[0].Value = DS.Tables[0].Rows[i]["TransNo"].ToString();
                        GrdType.Rows[J].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["TransDt"]).ToString("dd/MM/yyyy");
                        J++;
                    }
                }
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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

        }

        private void GrdRetToStore_CellValidated(object sender, DataGridViewCellEventArgs e)
        {

        }



        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }
        private void InnerDataDelMapItem(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                string ProductionNo = Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1]["EntryNo"].ToString() == InspectionNo) && (DtData6.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData6.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value)))
                        //if ((DtData6.Rows[j - 1]["EntryNo"].ToString() == InspectionNo) && (DtData6.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData6.Rows[j - 1]["ItemCode"].ToString() == TxtMapItemCode.Text) && (DtData6.Rows[j - 1]["RetItemCode"].ToString() == TxtMapItemCode.Text) && (DtData6.Rows[j - 1]["BinNo"].ToString() == TxtMapItemCode.Text) && (DtData6.Rows[j - 1]["ProductionNo"].ToString() == ProductionNo ))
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
        private void InnerDataDelSC(DataTable DT1)
        {
            try
            {
                String InspectionNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                string jobcard = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //if ((DtData4.Rows[j - 1]["EntryNo"].ToString() == InspectionNo) && (DtData4.Rows[j - 1]["JobCardNo"].ToString() == jobcard) && (DtData4.Rows[j - 1]["ItemCode"].ToString() == TxtRejPartCode.Text) && (DtData4.Rows[j - 1]["RetItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[7].Value)) && (DtData4.Rows[j - 1]["BinNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value)) && (DtData4.Rows[j - 1]["ProductionNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value)) )
                        //{
                        if ((DtData4.Rows[j - 1]["EntryNo"].ToString() == InspectionNo) && (DtData4.Rows[j - 1]["JobCardNo"].ToString() == jobcard))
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
        private void BtnRejOK_Click(object sender, EventArgs e)
        {

            try
            {
                InnerDataDelRP4(DtData4);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[7].Value);
                for (int i = 0; i < GrdRej.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdRej.Rows[i].Cells[2].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRej.Rows[i].Cells[2].Value = 0.00;
                        GrdRej.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejection Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;
                    DRow4 = DtData4.NewRow();
                    DRow4["TransNo"] = Convert.ToString(com);
                    DRow4["EntryNo"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value);
                    DRow4["JobcrdNo"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                    DRow4["ReturnItemCode"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value);
                    DRow4["ReasonCode"] = Convert.ToString(GrdRej.Rows[i].Cells[0].Value);
                    DRow4["ReasonName"] = Convert.ToString(GrdRej.Rows[i].Cells[1].Value);
                    DRow4["Qty"] = Convert.ToString(GrdRej.Rows[i].Cells[2].Value);
                    DRow4["SlNo"] = Convert.ToInt32(i + 1);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
                GrdProdRej.Visible = true;
                GrpReturnToParty.Visible = false;
                GrpReturnToParty.SendToBack();
                GrdRej.Visible = false;
                GrdRej.SendToBack();
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
            //}
        }

        private void GrdRej_DoubleClick(object sender, EventArgs e)
        {

        }

        private void GrdRej_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Reason");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdRej.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = false;
                }
            }

            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void InnerDataDelF2SC(DataTable DT1, String ReasonCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1][0].ToString() == VntInspNo) && (DtData4.Rows[j - 1][1].ToString() == ReasonCode))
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

        private void GrdRej_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdRej.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdRej, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Reason");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                        FrmV.ShowDialog(this);
                    }
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdRej.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdRej);
                    InnerDataDelF2SC(DtData4, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRej.Rows.Insert(GrdRej.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRej_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());

            }
        }

        private void GrdProdRej_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //for (int i = 0; i < GrdProdRej.Rows.Count - 1; i++)
            //{
            //    if (GrdProdRej.CurrentCell.ColumnIndex == 19)
            //    {
            //        if (Convert.ToDouble(GrdProdRej.Rows[i].Cells[16].Value) > 0)
            //        {
            //            GrdProdRej.Rows[i].Cells[17].Value = ((Convert.ToDouble(GrdProdRej.Rows[i].Cells[15].Value)) - ((Convert.ToDouble(GrdProdRej.Rows[i].Cells[16].Value)) + (Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value))));
            //            //GrdProdRej.Rows[i].Cells[15].Value = ((Convert.ToDouble(GrdProdRej.Rows[i].Cells[11].Value)) - (Convert.ToDouble(GrdProdRej.Rows[i].Cells[12].Value)) + (Convert.ToDouble(GrdProdRej.Rows[i].Cells[13].Value)));
            //        }
            //    }
            //    if ((Convert.ToDouble(GrdProdRej.Rows[i].Cells[15].Value)) < (Convert.ToDouble(GrdProdRej.Rows[i].Cells[16].Value) + Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value) + Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value)))
            //    {
            //        MessageBox.Show("Qty Mismatch", SW.strCompanyName);
            //        GrdProdRej.CurrentCell.Selected = true;
            //        GrdProdRej.CurrentCell.Value = "0.00";
            //        return;
            //    }
            //}
        }

        private void BtnRwOk_Click(object sender, EventArgs e)
        {


        }

        private void BtnRwCancel_Click(object sender, EventArgs e)
        {

        }

        private void BtnRejCancel_Click(object sender, EventArgs e)
        {
            GrpReturnToParty.Visible = false;
            GrpReturnToParty.SendToBack();
            GrdProdRej.Visible = true;
            GrdRej.Visible = false;
            GrdRej.SendToBack();
            GrdRej.Rows.Clear();
        }

        private void GrdRework_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void GrdRework_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
        }

        private void BtnMapItemOK_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelMapItem(DtData6);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[19].Value);
                for (int i = 0; i < GrdItemMap.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdItemMap.Rows[i].Cells[3].Value);
                    a = a + count;
                }
                for (int i = 0; i < GrdItemMap.RowCount - 1; i++)
                {
                    if (Convert.ToString(GrdItemMap.Rows[i].Cells[1].Value) == "" || Convert.ToString(GrdItemMap.Rows[i].Cells[1].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdItemMap.Rows[i].Cells[3].Value = 0.00;
                        GrdItemMap.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejection Quantity:" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdItemMap.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;
                    string jobcard = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                    DRow6 = DtData6.NewRow();
                    DRow6["EntryNo"] = Convert.ToString(com);
                    DRow6["JobCardNo"] = jobcard;
                    DRow6["ItemCode"] = TxtMapItemCode.Text;
                    DRow6["ReasonCode"] = Convert.ToString(GrdItemMap.Rows[i].Cells[1].Value);
                    DRow6["ReasonName"] = Convert.ToString(GrdItemMap.Rows[i].Cells[2].Value);
                    DRow6["ReworkCode"] = Convert.ToString(GrdItemMap.Rows[i].Cells[0].Value);
                    DRow6["ReworkQty"] = Convert.ToString(GrdItemMap.Rows[i].Cells[3].Value);
                    DRow6["RetItemCode"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[7].Value);
                    DRow6["BinNo"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value);
                    DRow6["ProductionNo"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value);
                    DRow6["SINo"] = Convert.ToInt32(i + 1);
                    DtData6.Rows.Add(DRow6);
                    DtAllocate6 = DtData6;
                }
                GrpMap.Visible = false;
                GrdProdRej.Visible = true;
            Skip:
                return;
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrdItemMap_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdItemMap.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("ReworkCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.Show(this);
                }
                if (GrdItemMap.CurrentCell.ColumnIndex == 1)
                {
                    Callsearch("ReworkReason");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdItemMap_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdItemMap.CurrentCell.ColumnIndex == 0)
                {
                    label40.Visible = true;
                }
                if (GrdItemMap.RowCount > 1)
                {
                    label41.Visible = true;
                }
                else
                {
                    label41.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdItemMap_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdItemMap.CurrentCell.ColumnIndex == 0)
                {
                    label40.Visible = false;
                }
                if (GrdItemMap.RowCount > 1)
                {
                    label41.Visible = true;
                }
                else
                {
                    label41.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF2ItemMap(DataTable DT1, String ReworkCode)
        {
            try
            {
                string VntInspNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1][0].ToString() == VntInspNo) && (DtData6.Rows[j - 1][1].ToString() == ReworkCode))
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

        private void GrdItemMap_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdItemMap, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdItemMap.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("ReworkCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdItemMap.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("ReworkReason");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                int keyCode1 = (int)Keys.F2;
                if ((int)e.KeyCode == keyCode1)
                {
                    String ReworkCode;
                    ReworkCode = Convert.ToString(GrdItemMap.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdItemMap);
                    InnerDataDelF2ItemMap(DtData6, ReworkCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdItemMap.Rows.Insert(GrdItemMap.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdItemMap);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdItemMap_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdItemMap);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnMapItemCancel_Click(object sender, EventArgs e)
        {
            GrpMap.Visible = false;
            GrdProdRej.Visible = true;
            GrdItemMap.Rows.Clear();
        }

        private void TxtEntDate_TextChanged(object sender, EventArgs e)
        {
            if (TxtEntDate.Text.Length == 10)
            {

                if (TxtEntDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Entry Date", Convert.ToDateTime(SW.SWDateNow()), Convert.ToDateTime(TxtEntDate.Text), "Current Date") == false)
                    {
                        TxtEntDate.Clear();

                    }
                }


                //if (TxtEntDate.Text != "")
                //{
                //    if (SW.EntryDtChkPrevLess("Entry Date", Convert.ToDateTime(SW.SWDateNowPrevious()), Convert.ToDateTime(TxtEntDate.Text), "Current Date") == false)
                //    {
                //        TxtEntDate.Clear();

                //    }
                //}

            }
        }

        private void label15_Click(object sender, EventArgs e)
        {

        }

        private void label9_Click(object sender, EventArgs e)
        {

        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void TxtFrom1_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom1.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom1.Text);
                        TxtFrom1.Clear();
                        TxtFrom1.Focus();
                    }
                    else
                    {
                        if (TxtTo1.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo1.Text), Convert.ToDateTime(TxtFrom1.Text), "To Date") == false)
                            {
                                TxtFrom1.Text = "";
                                TxtFrom1.Focus();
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

        private void TxtFrom1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtFrom1_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom1.Text != "")
                {
                    if (TxtFrom1.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom1.Text);
                        TxtFrom1.Clear();
                        TxtFrom1.Focus();
                    }
                    else
                    {
                        if (TxtTo1.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo1.Text), Convert.ToDateTime(TxtFrom1.Text), "To Date") == false)
                            {
                                TxtFrom1.Text = "";
                                TxtFrom1.Focus();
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

        private void dateTimePicker3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtFrom1.Text != "")
                {
                    if (TxtTo1.Text != "")
                    {
                        if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo1.Text), Convert.ToDateTime(TxtFrom1.Text), "To Date") == false)
                        {
                            TxtFrom1.Text = "";
                            TxtFrom1.Focus();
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

        private void dateTimePicker3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom1.Text = Convert.ToDateTime(dateTimePicker3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTo1_Enter(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom1.Text != "")
                {
                    if (TxtFrom1.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom1.Text);
                        TxtFrom1.Clear();
                        TxtFrom1.Focus();
                    }
                    else
                    {
                        if (TxtTo1.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo1.Text), Convert.ToDateTime(TxtFrom1.Text), "To Date") == false)
                            {
                                TxtFrom1.Text = "";
                                TxtFrom1.Focus();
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

        private void TxtTo1_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtTo1_Leave(object sender, EventArgs e)
        {
            try
            {
                LblSDate.Visible = false;
                if (TxtFrom1.Text != "")
                {
                    if (TxtFrom1.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom1.Text);
                        TxtFrom1.Clear();
                        TxtFrom1.Focus();
                    }
                    else
                    {
                        if (TxtTo1.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo1.Text), Convert.ToDateTime(TxtFrom1.Text), "To Date") == false)
                            {
                                TxtFrom1.Text = "";
                                TxtFrom1.Focus();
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

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtTo1.Text != "")
                {
                    if (TxtFrom1.Text != "")
                    {
                        if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom1.Text), Convert.ToDateTime(TxtTo1.Text), "From Date") == false)
                        {
                            TxtTo1.Text = "";
                            TxtTo1.Focus();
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

        private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtTo1.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtLocationCode.Text != "")
            //    {
            //        GrdProdRej.Rows.Clear();

            //            DataSet DS = new DataSet();
            //            DS = BL.SelectQuoationApproval("", "", "Selectdata",TxtJobcardNo.Text,TxtItemCode.Text);
            //            int row = DS.Tables[0].Rows.Count;
            //            if (row > 0)
            //            {
            //                for (int i = 0; i < row; i++)
            //                {
            //                    GrdProdRej.Rows.Add();
            //                    GrdProdRej.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
            //                    GrdProdRej.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["Date"]).ToString("dd/MM/yyyy");
            //                    GrdProdRej.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
            //                    GrdProdRej.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["itemCode"].ToString();
            //                    GrdProdRej.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
            //                    GrdProdRej.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
            //                    GrdProdRej.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
            //                    GrdProdRej.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["ProductionQty"].ToString();
            //                    GrdProdRej.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["ActualQty"].ToString();
            //                    GrdProdRej.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["RejectQty"].ToString();
            //                    GrdProdRej.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["RejectedReason"].ToString();
            //                    GrdProdRej.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
            //                    GrdProdRej.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["MachineName"].ToString();



            //                }
            //            }
            //            else
            //            {
            //                MessageBox.Show("No Records Found",SW.strCompanyName);
            //            }

            //    }
            //    else
            //    {
            //        MessageBox.Show("Select Location Code", SW.strCompanyName);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdProdRej_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value) != "")
                {

                    if (GrdProdRej.CurrentCell.ColumnIndex == 8)
                    {

                        GrdProdRej.SendToBack();
                        GrdProdRej.Visible = false;
                        GrpReturnToParty.Visible = true;
                        GrpReturnToParty.BringToFront();
                        GrdRej.Visible = true;
                        GrdRej.BringToFront();
                        GrpMap.Visible = false;
                        GrdItemMap.Visible = false;
                        GrdRej.Rows.Clear();

                        TxtRejEntNo.Text = TxtEntNo.Text;
                        TxtRejEntDt.Text = TxtEntDate.Text;
                        //TxtRejPartCode.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value);
                        //TxtRejPartName.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[5].Value);
                        // RejQty.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[17].Value);
                        //TxtRejJobNo.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);


                        if (DtData4.Rows.Count >= 1)
                        {
                            FillInnerGridScrap(DtData4, "DtData4");
                        }


                    }
                    if (GrdProdRej.CurrentCell.ColumnIndex == 7)
                    {
                        Double ProdQty,AccQty,RejQty;
                        ProdQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[5].Value);
                        AccQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[6].Value);
                        RejQty = ProdQty - AccQty;
                        GrdProdRej.CurrentRow.Cells[7].Value = Convert.ToString(RejQty);
                    }
                    /*  if (GrdProdRej.CurrentCell.ColumnIndex == 23)
                      {
                          if (Convert.ToDouble(GrdProdRej.CurrentRow.Cells[15].Value) > 0)
                          {
                              GrdProdRej.SendToBack();
                              GrdProdRej.Visible = false;
                              GrpReturnToParty.Visible = false;
                              GrdRej.Visible = false;
                              GrpMap.Visible = false;
                              GrdItemMap.Visible = false;
                              GrpREwrkMap.Visible = true;
                              GrdIemMap.Visible = true;
                              TxtMapItemInspNo.Text = TxtEntNo.Text;
                              TxtMapItemInspDate.Text = TxtEntDate.Text;
                              TxtItemPartCode.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value);
                              txtItemPartName.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[5].Value);
                              TxtItemQty.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[19].Value);
                              txtJobcardItemMap.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                              if (DtData7.Rows.Count >= 1)
                              {
                                  FillInnerRwMapItem(DtData7, "DtData7");
                              }
                              calQty();
                          }
                      }

                      if (GrdProdRej.CurrentCell.ColumnIndex == 20)
                      {
                          if (Convert.ToDouble(GrdProdRej.CurrentRow.Cells[19].Value) > 0)
                          {
                              GrdProdRej.SendToBack();
                              GrdProdRej.Visible = false;
                              GrpReturnToParty.Visible = false;
                              GrdRej.Visible = false;
                              GrpMap.Visible = true;
                              GrdItemMap.Visible = true;
                              GrdIemMap.Rows.Clear();
                            
                              // GrpScrap.ForeColor = Color.Black;
                              //GrpScrap.Height = 350;
                              //GrpScrap.Left = (this.Width / 2) - (GrpScrap.Width / 2);
                              //GrpScrap.Top = (this.Height / 3) - (GrpScrap.Height / 3);
                              TxtMapItemEntNo.Text = TxtEntNo.Text;
                              TxtMapItemEntDate.Text = TxtEntDate.Text;
                              TxtMapItemCode.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value);
                              TxtMApItemName.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[5].Value);
                              TxtMapItemQty.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[19].Value);
                              txtMapJobcardNo.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);

                              txtSItemCode.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[7].Value);
                              txtSBinNo.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value);
                            
                              if (DtData6.Rows.Count >= 1)
                              {
                                  FillInnerGridMapItem(DtData6, "DtData6");
                              }
                          }
                          else
                          {
                              InnerDataDelRP6(DtData6);
                              GrdItemMap.Rows.Clear();
                          }

                      }*/
                }

                if (GrdProdRej.CurrentCell.ColumnIndex == 18)
                {
                    if (Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value) != "" && Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value) != "")
                    {
                        TxtToolPrdNo.Text = TxtLocationCode.Text + TxtEntNo.Text + '/' + TxtAccYear.Text;
                        TxtToolPrdDate.Text = TxtEntDate.Text;
                        TxtToolItemCode.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value);
                        TxtToolItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtToolItemCode.Text);
                        TxtToolJobCardNo.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                        TxtToolQty.Text = Convert.ToString(GrdProdRej.CurrentRow.Cells[5].Value);
                        GrdProdRej.Visible = false;
                      
                        GrpTool.Visible = true;
                        GrpTool.BringToFront();

                        if (DtData8.Rows.Count >= 1)
                        {
                            FillToolGrid(DtData8, "DtData8");
                        }
                        else
                        {
                            GrdTool.Rows.Clear();
                            DataTable D = new DataTable();
                            D = BL.PrdEntrySelect("Tool", "", "", "", "","", Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value));
                            if (D.Rows.Count > 0)
                            {
                                for (int i = 0; i < D.Rows.Count; i++) 
                                {
                                    GrdTool.Rows.Add();
                                    GrdTool.Rows[i].Cells[0].Value = D.Rows[i]["ToolCode"].ToString();
                                    GrdTool.Rows[i].Cells[1].Value = D.Rows[i]["ToolName"].ToString();
                                    GrdTool.Rows[i].Cells[2].Value = D.Rows[i]["ToolLife"].ToString();
                                }
                                SW.SWRowHeaderNo(GrdTool);
                            }

                        }
                        MainVisibleStatus("Disable", this);
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }


        public void DataTable_Tool()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;
                ToolDataDel(DtData8);

                for (int i = 0; i < GrdTool.RowCount - 1; i++)
                {
                    DRow8 = DtData8.NewRow();
                    DRow8["ProductionNo"] = Convert.ToString(com);
                    DRow8["JobCardNo"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                    DRow8["ItemCode"] = Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value);

                    DRow8["ToolCode"] = Convert.ToString(GrdTool.Rows[i].Cells[0].Value);
                    DRow8["ToolName"] = Convert.ToString(GrdTool.Rows[i].Cells[1].Value);
                    DRow8["ToolLife"] = Convert.ToString(GrdTool.Rows[i].Cells[2].Value);
                    DRow8["SINO"] = Convert.ToInt16(i + 1);
                    DRow8["RowNo"] = Convert.ToInt16(GrdProdRej.CurrentCell.RowIndex + 1);
                    DtData8.Rows.Add(DRow8);
                    DtAllocate8 = DtData8;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ToolDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntNo.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                       
                        string JobCardNo = Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value);
                        string RetItemCode = Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value);
                        if ((DtData8.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo  & (DtData8.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData8.Rows[j - 1]["ItemCode"].ToString() == RetItemCode)))
                        {
                            DtData8.Rows.Remove(DtData8.Rows[j - 1]);
                        }
                        j -= 1;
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
        private void MainVisibleStatus(String Status, Form Frm)
        {
            try
            {
                if (Status == "Disable")
                {
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is DateTimePicker)
                            ((DateTimePicker)ReadOblyFl).Visible = false;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = false;
                    }
                }
                else if (Status == "Enable")
                {
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is TextBox)
                            ((TextBox)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Label)
                            ((Label)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is ComboBox)
                            ((ComboBox)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is DateTimePicker)
                            ((DateTimePicker)ReadOblyFl).Visible = true;
                    }
                    foreach (Control ReadOblyFl in Frm.Controls)
                    {
                        if (ReadOblyFl is Button)
                            ((Button)ReadOblyFl).Visible = true;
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

        private void FillToolGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData8")
                    {
                        GrdTool.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        double z = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData8.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim())  & (DtData8.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value)) & (DtData8.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[3].Value)))
                            {
                                GrdTool.Rows.Add();
                                GrdTool.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ToolCode"].ToString();
                                GrdTool.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ToolName"].ToString();
                                GrdTool.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ToolLife"].ToString();
                                intr += 1;
                            }
                        }
                        //TxtBinTotalQty.Text = z.ToString();
                        SW.SWRowHeaderNo(GrdTool);
                    }
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerRwMapItem(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdProdRej.CurrentRow.Cells[19].Value) != string.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData7")
                    {
                        GrdIemMap.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            //if ((DtData7.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()))
                            //MODIFIED BY HEMADEVI A
                            if ((DtData4.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && DtData4.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[4].Value) && DtData4.Rows[inti]["JobcardNo"].ToString() == Convert.ToString(GrdProdRej.CurrentRow.Cells[2].Value))
                            {
                                GrdIemMap.Rows.Add();
                                GrdIemMap.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReworkCode"].ToString();
                                GrdIemMap.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReworkQty"].ToString();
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

        private void GrdProdRej_DoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (CboProductType.Text == "FG")
                //{
                //    if (GrdProdRej.CurrentCell.ColumnIndex == 0)
                //    {
                //        Callsearch("Product");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                //        FrmV.Show(this);
                //    }
                //}
                //else if (CboProductType.Text == "Sub Assembly")
                //{
                //    if (GrdProdRej.CurrentCell.ColumnIndex == 0)
                //    {
                //        Callsearch("Product");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                //        FrmV.Show(this);
                //    }

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProdRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            Calculation();
        }

        private void GrdProdRej_CellValidated(object sender, DataGridViewCellEventArgs e)
        {


        }
        private void Calculation()
        {

            if (GrdProdRej.CurrentCell.ColumnIndex == 7)
            {
                Double ProdQty = 0, AccQty = 0, RejQty = 0;
                ProdQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[5].Value);
                AccQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[6].Value);
                RejQty = ProdQty - AccQty;
                GrdProdRej.CurrentRow.Cells[7].Value = Convert.ToString(RejQty);
            }
            /* Double InspQty = 0, AccQty = 0, ConAccQty = 0, RejQty = 0, RwQty = 0, LotSize = 0, TAccQty = 0, TRejQty = 0, TRwQty = 0;

             for (int i = 0; i < GrdProdRej.RowCount - 1; i++)
             {
                 InspQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[15].Value);
                 AccQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[16].Value);
                 //ConAccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[3].Value);

                 if (AccQty > InspQty)
                 {
                     MessageBox.Show("Accepted Qty Should Not Be Greater then Inspected Qty", SW.strCompanyName);
                     GrdProdRej.Rows[i].Cells[17].Value = "0.0";
                     GrdProdRej.Rows[i].Cells[19].Value = "0.0";
                     GrdProdRej.Rows[i].Cells[5].Value = "0.0";
                     //return;
                 }

                 if (Convert.ToDouble(InspQty - (AccQty + Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value))) > 0)
                 {
                     GrdProdRej.Rows[i].Cells[17].Value = Convert.ToDouble(InspQty - (AccQty + Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value)));
                 }
                 else
                 {
                     GrdProdRej.Rows[i].Cells[17].Value = "0.0";
                 }

                 if (Convert.ToDouble(InspQty - (AccQty + Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value))) > 0)
                 {
                     GrdProdRej.Rows[i].Cells[19].Value = Convert.ToDouble(InspQty - (AccQty + Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value)));
                 }
                 else
                 {
                     GrdProdRej.Rows[i].Cells[19].Value = "0.0";
                 }

                 RejQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value);
                 RwQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value);
             }*/
        }

        private void GrdProdRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {


            //Double InspQty = 0, AccQty = 0, ConAccQty = 0, RejQty = 0, RwQty = 0, LotSize = 0, TAccQty = 0, TRejQty = 0, TRwQty = 0;

            //for (int i = 0; i < GrdProdRej.RowCount - 1; i++)
            //{
            //    InspQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[15].Value);
            //    AccQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[16].Value);
            //    //ConAccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[3].Value);

            //    if (Convert.ToDouble(InspQty - (AccQty + Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value))) > 0)
            //    {
            //        GrdProdRej.Rows[i].Cells[19].Value = Convert.ToDouble(InspQty - (AccQty +  Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value)));
            //    }
            //    else
            //    {
            //        GrdProdRej.Rows[i].Cells[19].Value = "0.0";
            //    }

            //    if (Convert.ToDouble(InspQty - (AccQty + Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value))) > 0)
            //    {
            //        GrdProdRej.Rows[i].Cells[17].Value = Convert.ToDouble(InspQty - (AccQty +  Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value)));
            //    }
            //    else
            //    {
            //        GrdProdRej.Rows[i].Cells[17].Value = "0.0";
            //    }

            //    RejQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value);
            //    RwQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value);
            //}
            Calculation();
        }

        private void GrdProdRej_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    if (Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value) != "")
                    {
                        SW.SWGridLastColRowGen(GrdProdRej, 0, 13);
                    }
                    else
                    {
                        e.SuppressKeyPress = true;
                    }
                }

                if ((int)e.KeyCode == (int)Keys.F2)
                {
                    String ResonCode;
                    ResonCode = Convert.ToString(GrdProdRej.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdProdRej);
                    InnerDataDelF2SC(DtData4, ResonCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdProdRej.Rows.Insert(GrdProdRej.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdProdRej);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProdRej_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProdRej);
        }

        private void GrdProdRej_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdProdRej);
        }

        private void PnlMain_Paint(object sender, PaintEventArgs e)
        {

        }

        private void dataGridViewEx1_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdIemMap.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("ReworkCode1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dataGridViewEx1_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdIemMap.CurrentCell.ColumnIndex == 0)
                {
                    label26.Visible = true;
                }
                if (GrdIemMap.RowCount > 1)
                {
                    label27.Visible = true;
                }
                else
                {
                    label27.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dataGridViewEx1_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdIemMap.CurrentCell.ColumnIndex == 0)
                {
                    label26.Visible = false;
                }
                if (GrdItemMap.RowCount > 1)
                {
                    label27.Visible = true;
                }
                else
                {
                    label27.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dataGridViewEx1_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdIemMap, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIemMap.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("ReworkCode1");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                int keyCode1 = (int)Keys.F2;
                if ((int)e.KeyCode == keyCode1)
                {
                    String ReworkCode;
                    ReworkCode = Convert.ToString(GrdIemMap.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdIemMap);
                    InnerDataDelF2ItemMap(DtData5, ReworkCode);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdIemMap.Rows.Insert(GrdIemMap.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdIemMap);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dataGridViewEx1_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIemMap);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        //private void InnerDataDelItemMap(DataTable DT1)
        //{
        //    try
        //    {
        //        String InspectNo = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + "/" + TxtAccYear.Text);
        //        int j = 0;
        //        j = DT1.Rows.Count;
        //        if ((j > 0))
        //        {
        //            while ((j > 0))
        //            {
        //                if (DtData5.Rows[j - 1][0].ToString() == InspectNo)
        //                {
        //                    DtData5.Rows.Remove(DtData5.Rows[j - 1]);
        //                }
        //                j -= 1;
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void button3_Click(object sender, EventArgs e)
        {


        }

        private void button2_Click(object sender, EventArgs e)
        {

        }
        private void InnerDataDelItemMap(DataTable DT1)
        {
            try
            {
                String InspectNo = Convert.ToString(TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if (DtData7.Rows[j - 1][0].ToString() == InspectNo)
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

        private void BtnItemok_Click(object sender, EventArgs e)
        {
            try
            {
                InnerDataDelItemMap(DtData7);
                Double count = 0.0, a = 0.0;
                Double VntQty;
                VntQty = Convert.ToDouble(GrdProdRej.CurrentRow.Cells[15].Value);
                //for (int i = 0; i < GrdIemMap.Rows.Count - 1; i++)
                //{
                //    count = Convert.ToDouble(GrdIemMap.Rows[i].Cells[1].Value);
                //    a = a + count;
                //}
                a = Convert.ToDouble(txtTotQty.Text);
                for (int i = 0; i < GrdIemMap.RowCount - i; i++)
                {
                    if (Convert.ToString(GrdIemMap.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdIemMap.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Rework Code should not be empty", SW.strCompanyName);
                        GrdIemMap.Rows[i].Cells[1].Value = 0.00;
                        GrdIemMap.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        if (Convert.ToDouble(VntQty) != a)
                        {
                            MessageBox.Show("Total Quantity mismatch with Rejected Quantity::" + VntQty);
                            return;
                        }
                    }
                }
                for (int i = 0; i < GrdIemMap.RowCount - 1; i++)
                {
                    String com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;
                    DRow7 = DtData7.NewRow();
                    DRow7["EntryNo"] = Convert.ToString(com);
                    DRow7["ItemCode"] = TxtItemPartCode.Text;
                    DRow7["ReworkCode"] = Convert.ToString(GrdIemMap.Rows[i].Cells[0].Value);
                    DRow7["ReworkQty"] = Convert.ToString(GrdIemMap.Rows[i].Cells[1].Value);
                    DRow7["SINo"] = Convert.ToInt32(i + 1);
                    DtData7.Rows.Add(DRow7);
                    DtAllocate7 = DtData7;
                }
                GrpREwrkMap.Visible = false;
                GrdProdRej.Visible = true;
            //GrpReturnToParty.Visible = true;
            //GrpMap.Visible = true;
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void btncancelItem_Click(object sender, EventArgs e)
        {
            try
            {
                GrdIemMap.Rows.Clear();
                GrpREwrkMap.Visible = false;
                GrdProdRej.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIemMap_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //Double innerQty = 0;
            //txtTotQty.Text=Convert.ToDouble(GrdIemMap.ro
        }

        private void GrdIemMap_CellEndEdit_1(object sender, DataGridViewCellEventArgs e)
        {
            calQty();
        }
        public void calQty()
        {
            double totalQty = 0.00;

            for (int i = 0; i < GrdIemMap.Rows.Count; i++)
            {
                totalQty = totalQty + Convert.ToDouble(GrdIemMap.Rows[i].Cells[1].Value);
            }
            txtTotQty.Text = Convert.ToString(totalQty);
        }


        bool ChkQtyValidate()
        {
            bool ChkQty = true;

            double InspQty = 0, AccQty = 0, RejQty = 0, RwQty = 0;
            string RejType;

            for (int i = 0; i < GrdProdRej.Rows.Count - 1; i++)
            {

                InspQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[15].Value);
                AccQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[16].Value);
                RejQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[17].Value);
                RwQty = Convert.ToDouble(GrdProdRej.Rows[i].Cells[19].Value);
                RejType = Convert.ToString(GrdProdRej.Rows[i].Cells[22].Value);


                if (AccQty > 0 || RejQty > 0 || RwQty > 0)
                {

                    //if (RejType.ToString() == "")
                    //{
                    //    MessageBox.Show("Rejection Type Should Be Must,Row Number -- >" + (i+1) , SW.strCompanyName);
                    //    ChkQty = false;
                    //    break;
                    //}
                    //if ((InspQty - (AccQty + RejQty + RwQty)) != 0)
                    //{
                    //    MessageBox.Show("Inspection Qty Mismatched,Row Number -->" + (i + 1), SW.strCompanyName);
                    //    ChkQty = false;
                    //    break;
                    //}


                    if ((AccQty > InspQty))
                    {
                        MessageBox.Show("Accepted Qty should not be greater than Inspected Qty", SW.strCompanyName);
                        ChkQty = false;
                        break;
                    }
                }




            }
            return ChkQty;
        }

        private void TxtJobcardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("JobCarNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtJobcardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCarNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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

        private void TxtJobcardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("JobCarNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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

        private void TxtItemCode_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("MainItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.Show(this);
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
                if (BtnSubmitNew.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("MainItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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

        private void TxtItemCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("MainItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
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
        //}


        public void DisplayHeaderTable(String EntryNo, String Type)
        {

            DataSet DS = new DataSet();
            DS = BL.SelectQuoationApproval("", "", "SelectHd", "", "", EntryNo);

            int row = DS.Tables[0].Rows.Count;
            int J = GrdProdRej.Rows.Count - 1;
            if (row > 0)
            {
                TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                TxtlocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtJobcardNo.Text = DS.Tables[0].Rows[0]["JobCardNo"].ToString();
                TxtItemCode.Text = DS.Tables[0].Rows[0]["ItemCode"].ToString();
                TxtJobCardQty.Text = DS.Tables[0].Rows[0]["JobCardQty"].ToString();
                TxtItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);


            }


        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtLocationCode.Clear();
            TxtlocationName.Clear();
            TxtSEntNo.Clear();
            FillGrid();
            
        }

        private void TxtJobcardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmitNew.Text == "&Submit")
                {
                    Callsearch("JobCarNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductionRejection");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFrom1_TextChanged(object sender, EventArgs e)
        {

        }

        private void BtnToolOk_Click(object sender, EventArgs e)
        {
            try
            {
                {
                    GrpTool.Visible = false;
                    GrpTool.SendToBack();
                    GrdProdRej.Visible = true;
                   
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnToolCancel_Click(object sender, EventArgs e)
        {

            GrpTool.Visible = false;
            GrpTool.SendToBack();
            GrdTool.Rows.Clear();
            GrdProdRej.Visible = true;
        }
        public void DisplayTool(String EntryNo, String Type)
        {
            try
            {
                DtData8 = BL.SelectQuoationCheck("", "", "SelectTool", "", "", Convert.ToString(GrdType.CurrentRow.Cells[0].Value));
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

    }
}
