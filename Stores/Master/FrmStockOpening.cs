using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.IO;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.C1Excel;
using C1.Win.C1FlexGrid;
using CrystalDecisions.Shared;
using CrystalDecisions.CrystalReports.Engine;
using ZXing;


namespace SWOT_MFG
{
    public partial class FrmStockopening : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult;
        DataTable DtData = new DataTable();
        DataTable DtAllocate = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        ReportDocument RptOut = new ReportDocument();
        DataTable DtData2 = new DataTable();
        DataTable DtAllocate2 = new DataTable();

        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7 = null;
        DataRow DRow72 = null;
        DataTable DtData72 = new DataTable();
        DataTable DtAllocate72 = new DataTable();
        DataTable dt1 = new DataTable();
        DataTable dt = new DataTable();
        SqlConnection con;
        string SLocationCode = "";
        int Incno = 0;
        
        public FrmStockopening()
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
            String StrFlagtype = "";
            if (StrAction == "Save")
            {

                CodeGenNew();
                StrFlagtype = "Insert";
                InsertTable(StrFlagtype);
            }
            else if (StrAction == "Update")
            {
                StrFlagtype = "Update";
                InsertTable(StrFlagtype);
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Item Wise Opening");
              
                if (MdlAuto.StrAdd == "0")
                {
                    MessageBox.Show("Insert not allow", CompanyName);
                    return;
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    OverAllDiffQty();
                }
                else
                {
                    StrAction = "Update";
                }
                if (ChkInnerQtyLOt() == false)
                {
                    return;
                } 
                if (SW.ValidateForm(this))
                {

                    if (SW.SWGridValidate(GrdStkOpen))
                    {
                        if (cboType.Text == "FG")
                        {
                            if (ChkInnerQty() == false)
                            {
                                return;
                            }
                        }

                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            LotSerialNoGeneration();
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
        private bool ChkInnerQtyLOt()
        {

            bool LotValue = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            try
            {
                //DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                //           DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));

                for (int i = 0; i < GrdStkOpen.Rows.Count - 1; i++)
                {
                    string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdStkOpen.Rows[i].Cells[2].Value));
                    if (a == "Yes")
                    {
                        if (ChkInnerQtyLinq(Convert.ToString(GrdStkOpen.Rows[i].Cells[2].Value), Convert.ToDouble(GrdStkOpen.Rows[i].Cells[7].Value), LotValue) == false)
                        {
                            return false;
                        }
                    }
                }
                //DTMain.Rows.Clear();
            }
            catch (Exception ex)
            {
                MessageBox.Show("" + ex + "");
            }
            return LotValue;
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

            return LotValue;

        }

        private void InsertTable(string FlagType)
        {
            byte[] imgbyte1 = null;
            string Inc = "Swot";
            using
                 (System.IO.MemoryStream ms = new System.IO.MemoryStream())
            {

                var rslt = SW.GenerateBarCode(500, 200, Inc);
                rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                imgbyte1 = ms.ToArray();
            }
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            dt.Rows.Clear();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            string com =TxtLocationCode.Text+""+ TxtEntNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
          
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("RetItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("ActualQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("PhysicalQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("DiffQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
       
            for (int i = 0; i < GrdStkOpen.RowCount - 1; i++)
            {
                if (Convert.ToDouble(GrdStkOpen.Rows[i].Cells[6].Value)>0  || Convert.ToDouble(GrdStkOpen.Rows[i].Cells[7].Value)>0)
                {
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = com.ToString();
                    DRow["ItemCode"] = Convert.ToString(GrdStkOpen.Rows[i].Cells[2].Value);
                    DRow["RetItemCode"] = Convert.ToString(GrdStkOpen.Rows[i].Cells[14].Value);
                    DRow["RetItemName"] = Convert.ToString(GrdStkOpen.Rows[i].Cells[15].Value);
                    DRow["JobCardNo"] = Convert.ToString(GrdStkOpen.Rows[i].Cells[13].Value);
                    DRow["ActualQty"] = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[6].Value);
                    DRow["PhysicalQty"] = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[7].Value);
                    DRow["DiffQty"] = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[8].Value);
                    //DRow["UOM"] = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[9].Value);
                    DRow["SlNo"] = Convert.ToInt32(i + 1);
                    DRow["Rate"] = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[17].Value);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }

            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtAllocate7 = DtData7;
            DtAllocate72 = DtData72;

            dt = BL.OpeningStock(TxtLocationCode.Text, com.ToString(), txtEntDate.Text, TxtAccYear.Text, cboType.Text, Incno, DtAllocate,
                DtAllocate1, DtAllocate2, txtRemarks.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType,
                DtAllocate7, imgbyte1, DtAllocate72, txtfileupload.Text);

            StrErrorResult = BL.checkErrorinDatatable(dt);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + dt.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GenerateBarCode();
               // print();
                SW.SWCntrlsClear(this);
                GrdStkOpen.Rows.Clear();
                DtData.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData7.Rows.Clear();
                SW.SetFunctionalrights("Stores", "Item Wise Opening");
                StrAction = "Save";
                CodeGen();
                SW.SWFormButtonStatus(this, "Save");
                GrdLot.Rows.Clear();
                PnlLot.Visible = false;
                PnlLot.SendToBack();
                TxtEntNo.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + StrErrorResult.ToString());
            }
        }

        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {

                txtEntDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                dt = BL.OpeningStockSelectDt("CodeGen", "", MdlAuto.StrAccYear, TxtLocationCode.Text,"","");
                Incno = 0;
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["IncNo"] == DBNull.Value)
                    {
                        Incno = 1;
                    }
                    else
                    {
                        Incno = Convert.ToInt32(dt.Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtEntNo.Text = "OP"+""+ Convert.ToString(string.Format("{0:D5}", Incno));

                if (SW.SWValidateDate(Convert.ToDateTime(txtEntDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    txtEntDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
            }
        }


        private void CodeGenNew()
        {
            if (TxtLocationCode.Text != "")
            {
                dt = BL.OpeningStockSelectDt("CodeGen", "", MdlAuto.StrAccYear, TxtLocationCode.Text,"","");
                Incno = 0;
                if (dt.Rows.Count > 0)
                {
                    if (dt.Rows[0]["IncNo"] == DBNull.Value)
                    {
                        Incno = 1;
                    }
                    else
                    {
                        Incno = Convert.ToInt32(dt.Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtEntNo.Text = "OP" + "" + Convert.ToString(string.Format("{0:D5}", Incno));
            }
        }         


        private void FillGrid()
        {
            //GrdType.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.OpeningStockSelectDt("Fill", TxtSEntNo.Text , MdlAuto.StrAccYear, TxtSLocCode .Text, TxtFrom.Text, TxtTo.Text);
            if (dtf.Rows.Count > 0)
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dtf;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dtf;
                GrdType.Refresh();
            }
              /*  for (int i = 0; i < dtf.Rows.Count; i++)
                {
                    GrdType.Rows.Add();

                    GrdType.Rows[i].Cells[0].Value = dtf.Rows[i]["EntryNo"].ToString();
                    GrdType.Rows[i].Cells[1].Value = (Convert.ToDateTime(dtf.Rows[i]["EntDt"])).ToString("dd/MM/yyyy");
                    GrdType.Rows[i].Cells[2].Value = dtf.Rows[i]["LocationCode"].ToString();
                    GrdType.Rows[i].Cells[3].Value = dtf.Rows[i]["LocationName"].ToString();
                }*/
            
        }      
         
        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Item Wise Opening");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    GrdLot.Rows.Clear();
                    PnlLot.Visible = false;
                    PnlLot.SendToBack();
                    GrdStkOpen.Rows.Clear();
                    CodeGen();
                    DtData7.Rows.Clear();
                    LotSerialNoGeneration();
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSEntNo.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                GrdSlNo.Rows.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                } 
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                       
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "EntryNo":
                        SW.SWComSearch("select Distinct EntryNo,EntDt,LocationCode from Tbl_ItemOpenStkHd where LocationCode = '" + TxtSLocCode.Text + "' and AccYear = '" + MdlAuto.StrAccYear + "' and Entdt  between CONVERT(Datetime,'" + TxtFrom.Text + "', 103)  and  CONVERT(Datetime,'" + TxtTo.Text + "', 103) ", "EntryNo", "EntryNo", "EntDt", this, "where", "Entry No", "Entry Date", "Desc", "LocationCode", "Location Code", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Item":
                        if (cboType.Text == "FG")
                        {
                            SW.SWComSearch("select b.MainGroupCode,b.MainGroupName,a.ItemCode,a.ItemName,a.uom,a.CustomerPartNo from Tbl_ItemHd a,Tbl_MainGroup b where a.MainGroup=b.MainGroupCode and a.MainGroup='FG'", "Item", "b.MainGroupCode", "b.MainGroupName", this, "where", "Group Code", "Group Name ", "Desc", "a.Itemcode", "Item Code", "a.ItemName", "Item Name", "a.CustomerPartNo", "Customer Part No", "a.uom", "Uom", "", "", "", 0, "");
                        }
                        else
                        {
                            string Gateinward = SW.SWGet_Name("GateInwardApplicable", "Tbl_StoresSettingScreen", "1", "1");
                            if (Gateinward == "No")
                            {
                                SW.SWComSearch("select a.MainGroup,a.MainGroupName,a.ItemCode,a.ItemName,a.uom,a.CustomerPartNo from ViwItemAllDetails a  where 1=1  ", "Item", "a.MainGroup", "a.MainGroupName", this, "where", "Group Code", "Group Name ", "Desc", "a.Itemcode", "Item Code", "a.ItemName", "Item Name", "a.uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                            }
                            else
                            {
                                SW.SWComSearch("select b.MainGroupCode,b.MainGroupName,a.ItemCode,a.ItemName,a.uom,a.CustomerPartNo from Tbl_ItemHd a,Tbl_MainGroup b where a.MainGroup=b.MainGroupCode and a.Inactivate='0' and  a.MainGroup<>'FG' and a.maingroup<>'SF' ", "Item", "b.MainGroupCode", "b.MainGroupName", this, "where", "Group Code", "Group Name ", "Desc", "a.Itemcode", "Item Code", "a.ItemName", "Item Name", "a.uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", 0, "");
                            }
                        }

                            
                            break;
                    case "BatchLocation":
                        SW.SWComSearch("select distinct MfgPreFix,MfgCode,MfgName from Tbl_MFGLocation", "BatchLocation", "MfgPreFix", "MfgCode", this, "", "MFG Location", "Vendor Code", "ASC", "MfgName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                        //SW.SWComSearch("select distinct LocationCode,LocationName,StateName from Tbl_Location", "BatchLocation", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "ASC", "StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //break;

                    case "WipItem":

                        SW.SWComSearch("select distinct b.MainGroupCode,b.MainGroupName,a.ItemCode,c.ItemName,c.uom,a.OpCode,a.RetItemCode from Tbl_FlowProcessDt a,Tbl_MainGroup b,Tbl_ItemHd c where a.ItemCode=c.ItemCode and c.MainGroup=b.MainGroupCode", "WipItem", "b.MainGroupCode", "b.MainGroupName", this, "where", "Group Code", "Group Name ", "Desc", "a.Itemcode", "Item Code", "c.ItemName", "Item Name", "a.uom", "Uom", "a.OpCode", "Operation Code", "a.RetItemCode", "Return ItemCode", "", 0, "");
                            break;
                    case "SLocation":
                            SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_ItemOpenStkHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
              

                    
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtLocationCode.Text = FrmView.listvar;
                    TxtLocationName.Text = FrmView.ListSubVar;
                    CodeGen();
                    break;

                case "EntryNo":
                    TxtSEntNo.Text = FrmView.listvar;
                    SLocationCode = FrmView.ListSubVar1;
                     break;

                case "Item":
                    int RowCount = GrdStkOpen.RowCount;
                    if ((GrdStkOpen.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        if (SW.SWGridCheckReapted(GrdStkOpen, FrmView.ListSubVar1, 2))
                        {
                            RowCount = GrdStkOpen.RowCount;
                            GrdStkOpen.Rows.Add();
                            GrdStkOpen.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GrdStkOpen.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdStkOpen.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdStkOpen.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdStkOpen.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar3;
                          
                            GrdStkOpen.Rows[RowCount - 1].Cells[7].Selected = true;
                            GrdStkOpen.CurrentCell = GrdStkOpen.Rows[RowCount - 1].Cells[7];
                            
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdStkOpen, FrmView.ListSubVar1, 2))
                        {
                            GrdStkOpen.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdStkOpen.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdStkOpen.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdStkOpen.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdStkOpen.CurrentRow.Cells[9].Value = FrmView.ListSubVar3;
                            
                            GrdStkOpen.CurrentRow.Cells[7].Selected = true;
                            GrdStkOpen.CurrentCell = GrdStkOpen.CurrentRow.Cells[7];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;
                case "WipItem":
                    int RowCount1 = GrdStkOpen.RowCount;
                    if ((GrdStkOpen.CurrentCell.RowIndex + 1) == RowCount1)
                    {
                        if (SW.SWGridCheckReapted(GrdStkOpen, FrmView.ListSubVar1, 2))
                        {
                            RowCount1 = GrdStkOpen.RowCount;
                            GrdStkOpen.Rows.Add();
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[0].Value = FrmView.listvar;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[1].Value = FrmView.ListSubVar;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[2].Value = FrmView.ListSubVar1;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[3].Value = FrmView.ListSubVar2;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[9].Value = FrmView.ListSubVar3;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[4].Value = FrmView.ListSubVar4;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[5].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(GrdStkOpen.Rows[RowCount1 - 1].Cells[4].Value));
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[14].Value = FrmView.ListSubVar5;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[15].Value = SW.SWGet_Name("RetItemName", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(GrdStkOpen.Rows[RowCount1 - 1].Cells[14].Value));
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[13].Value = TxtLocationCode.Text + "-" + TxtEntNo.Text + "-" + Convert.ToString(RowCount1) + "/" + TxtAccYear.Text;
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[7].Selected = true;
                            GrdStkOpen.CurrentCell = GrdStkOpen.Rows[RowCount1 - 1].Cells[7];

                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    else
                    {
                        if (SW.SWGridCheckReapted(GrdStkOpen, FrmView.ListSubVar1, 2))
                        {
                            GrdStkOpen.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GrdStkOpen.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            GrdStkOpen.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                            GrdStkOpen.CurrentRow.Cells[3].Value = FrmView.ListSubVar2;
                            GrdStkOpen.CurrentRow.Cells[9].Value = FrmView.ListSubVar3;
                            GrdStkOpen.CurrentRow.Cells[4].Value = FrmView.ListSubVar4;
                            GrdStkOpen.CurrentRow.Cells[5].Value = SW.SWGet_Name("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(GrdStkOpen.CurrentRow.Cells[4].Value));
                            GrdStkOpen.CurrentRow.Cells[14].Value = FrmView.ListSubVar5;
                            GrdStkOpen.CurrentRow.Cells[15].Value = SW.SWGet_Name("RetItemName", "Tbl_FlowProcessDt", "RetItemCode", Convert.ToString(GrdStkOpen.CurrentRow.Cells[14].Value));
                            GrdStkOpen.Rows[RowCount1 - 1].Cells[13].Value = TxtLocationCode.Text + "-" + TxtEntNo.Text + "-" + Convert.ToString(RowCount1) + "/" + TxtAccYear.Text;
                            GrdStkOpen.CurrentRow.Cells[7].Selected = true;
                            GrdStkOpen.CurrentCell = GrdStkOpen.CurrentRow.Cells[7];
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                    }
                    break;

                case "SLocation":
                    TxtSLocCode.Text = FrmView.listvar;
                    TxtSLocName.Text = FrmView.ListSubVar;
                    break;

                case "BatchLocation":
                    RowCount = GrdOpenSerialNo.RowCount;
                    if ((GrdOpenSerialNo.CurrentCell.RowIndex + 1) == RowCount)
                    {
                        RowCount = GrdOpenSerialNo.RowCount;
                        GrdOpenSerialNo.Rows.Add();
                        GrdOpenSerialNo.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                        GrdOpenSerialNo.Rows[RowCount - 1].Cells[1].Selected = true;
                        GrdOpenSerialNo.CurrentCell = GrdOpenSerialNo.Rows[RowCount - 1].Cells[1];
                    }
                    else
                    {
                        GrdOpenSerialNo.CurrentRow.Cells[0].Value = FrmView.listvar;
                        GrdOpenSerialNo.CurrentRow.Cells[1].Selected = true;
                        GrdOpenSerialNo.CurrentCell = GrdOpenSerialNo.CurrentRow.Cells[1];
                    }
                    break;
                
            }
        }

        private void tbCntrlStax_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tbCntrlStax.SelectedTab.Text == "View")
                {

                    SW.SWCntrlsClear(this);
                    GrdSlNo.Rows.Clear();
                  
                    CodeGen();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdStkOpen.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), Convert.ToString(SW.UserName));
                MessageBox.Show(ex.Message.ToString());
            }
        }

       

         

      
        private void BtnSubmit_Click_1(object sender, EventArgs e)
        {
            
        }


        private void GrdSlNo_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSlNo);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSlNo_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSlNo);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("EntryNo");
                    FrmView Frmv = new FrmView(this, "OpeningStock");
                    Frmv.ShowDialog();
                    e.Handled = true;
                }

                else
                {
                    MessageBox.Show("LocationCode is must");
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



        private void TxtSEntNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (TxtSLocCode.Text != "")
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    MessageBox.Show("LocationCode Is Must");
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


        private void TxtSEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (TxtSLocCode.Text != "")
                        {
                            Callsearch("EntryNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            MessageBox.Show("LocationCode is must");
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }


        
        private void txtEntNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
                {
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

        private void txtEntNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text != "&Submit")
                {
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

           

        private void btnOk_Click(object sender, EventArgs e)
        {


            try
            {

                DataRow DRow1 = null;
                DataRow DRow2 = null;
                
                //double count = 0.0;
                string Location = "", Batch = "";
                double StartNo = 0.0, EndNo = 0.0;
                 

                if (Math.Round(Convert.ToDouble(TxtSlQty.Text),0) == Math.Round(Convert.ToDouble(TxtTotalQty.Text),0))
                {

                    GrdSlNo.Rows.Clear();
                    for (int i = 0; i < GrdOpenSerialNo.RowCount - 1; i++)
                    {
                        Location = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[0].Value);
                        Batch = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[1].Value);
                        StartNo = Convert.ToDouble(GrdOpenSerialNo.Rows[i].Cells[2].Value);
                        EndNo = Convert.ToDouble(GrdOpenSerialNo.Rows[i].Cells[3].Value);



                        if (ChkInnerSerialNo() == false)
                        {
                            return;
                        }


                        DataSet DS = new DataSet();
                        int SlCount = 0;


                        string GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                        DS = BL.InvoiceDatas("ChkSlNoInOpening", TxtLocationCode.Text, "", TxtItemCode.Text, Batch, StartNo, EndNo, GroupCode, "", Location);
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


                    InnerDataDelMain(DtData2);
                    for (int i = 0; i < GrdOpenSerialNo.RowCount - 1; i++)
                    {
                        string com = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                        DRow2 = DtData2.NewRow();
                        DRow2["EntryNo"] = Convert.ToString(com);
                        DRow2["ItemCode"] = Convert.ToString(TxtItemCode.Text);
                        DRow2["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                        DRow2["MfgLocationCode"] = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[0].Value);
                        DRow2["BatchNo"] = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[1].Value);
                        DRow2["StartingNo"] = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[2].Value);
                        DRow2["EndingNo"] = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[3].Value);
                        DRow2["SlNo"] = Convert.ToInt32(i + 1);
                        DRow2["RowNo"] = Convert.ToInt32(GrdStkOpen.CurrentCell.RowIndex + 1);
                        DtData2.Rows.Add(DRow2);
                        DtAllocate2 = DtData2;
                    }
                    
                    
                    InnerDataDel(DtData1);
                    for (int i = 0; i < GrdSlNo.RowCount - 1; i++)
                    {
                        string com =TxtLocationCode.Text+""+TxtEntNo.Text + "/" + TxtAccYear.Text;
                        DRow1 = DtData1.NewRow();
                        DRow1["EntryNo"] = Convert.ToString(com);
                        DRow1["LocationCode"] = Convert.ToString(TxtLocationCode.Text);
                        DRow1["MfgLocationCode"] = Convert.ToString(GrdSlNo.Rows[i].Cells[0].Value);
                        DRow1["ItemCode"] = Convert.ToString(TxtItemCode.Text);
                        DRow1["BatchNo"] = Convert.ToString(GrdSlNo.Rows[i].Cells[1].Value);
                        DRow1["BatchQty"] = Convert.ToDouble(GrdSlNo.Rows[i].Cells[2].Value);
                        DRow1["SerialNo"] = Convert.ToString(GrdSlNo.Rows[i].Cells[3].Value);
                        DRow1["BSlNo"] = Convert.ToDouble(GrdSlNo.Rows[i].Cells[4].Value);
                        DRow1["SlNo"] = Convert.ToInt32(i + 1);
                        DRow1["RowNo"] = Convert.ToInt32(GrdStkOpen.CurrentCell.RowIndex + 1);
                        DtData1.Rows.Add(DRow1);
                        DtAllocate1 = DtData1;
                    }

                    foreach (DataGridViewRow dgvrow in GrdStkOpen.Rows)
                    {
                        GrdStkOpen.CurrentRow.DefaultCellStyle.BackColor = Color.YellowGreen;
                    }

                    PnlSlNo.Visible = false;
                     
                     
                }
                else
                {
                    MessageBox.Show("Opening Qty Mismatched::", SW.strCompanyName);
                }
            

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private bool ChkInnerSerialNo()
        {

            bool ChkQty = true;


            DataSet DS = new DataSet();
            string MfgLocation = "", BatchNo = "", GroupCode = "";
            double StNo = 0.0, EndNo = 0.0;

            for (int i = 0; i < GrdOpenSerialNo.Rows.Count - 1; i++)
            {


                MfgLocation = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[0].Value);
                BatchNo = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[1].Value);
                GroupCode = SW.SWGet_Name("SubGroup", "Tbl_ItemHd", "ItemCode", TxtItemCode.Text);
                StNo = Convert.ToDouble(GrdOpenSerialNo.Rows[i].Cells[2].Value);
                EndNo = Convert.ToDouble(GrdOpenSerialNo.Rows[i].Cells[3].Value);


                DS = BL.SupplierGrnInnerSlNo(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, MfgLocation, BatchNo, GroupCode, StNo, EndNo, DtData1, "InnerChk");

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


        private void btnPnlCancel_Click(object sender, EventArgs e)
        {
            PnlSlNo.Visible = false;
            GrdSlNo.Rows.Clear();
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text+""+TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string ItemCode = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);
                         
                        if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == InvNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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


        private void InnerDataDelMain(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string ItemCode = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);

                        if ((DtData2.Rows[j - 1]["EntryNo"].ToString() == InvNo && DtData2.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                FrmV.ShowDialog(this);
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
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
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

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtLocationName, LblHelp, 0);
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
            CodeGen();
        }

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {


            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Item Wise Opening");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";


                        DisplayHeaderTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplayDtTable(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplaySerialNo(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplaySerialMain(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplayLot(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        DisplayCutBitLot(Convert.ToString(GrdType.CurrentRow.Cells[0].Value), "", Convert.ToString(GrdType.CurrentRow.Cells[2].Value));
                        tbCntrlStax.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        
                    }
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            



        }
        public void DisplayCutBitLot(String EntryNo, String Type, String LocCode)
        {
            try
            {
                Type = "SelectCutBit";
                DtData72 = BL.OpeningStockSelectDt(Type, EntryNo, TxtAccYear.Text, LocCode, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayLot(String EntryNo, String Type, String LocCode)
        {
            try
            {
                Type = "SelectLot";
                DtData7 = BL.OpeningStockSelectDt(Type, EntryNo, TxtAccYear.Text, LocCode, "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String Entryno,string LocCode)
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.OpeningStockSelectDt("SelectHD", Entryno, "", LocCode,"","");
                int row = DT.Rows.Count;
                if (row > 0)
                {

                    TxtLocationCode.Text = DT.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Convert.ToString(DT.Rows[0]["LocationCode"]));
                        string[] no = Entryno.Split('/');
                        TxtEntNo.Text = no[0].Substring(no[0].Length-7,7);
                        TxtAccYear.Text = DT.Rows[0]["AccYear"].ToString();
                        txtEntDate.Text = (Convert.ToDateTime(DT.Rows[0]["EntDt"]).ToString("dd/MM/yyyy"));
                        txtRemarks.Text = DT.Rows[0]["Remarks"].ToString();
                        cboType.Text = DT.Rows[0]["ItemType"].ToString();
                        txtfileupload.Text = DT.Rows[0]["FilePath"].ToString();

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String Entryno, string LocCode)
        {
            try
            {
                DataTable DT= new DataTable();
                DT = BL.OpeningStockSelectDt("SelectDt", Entryno, "", LocCode,"","");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    GrdStkOpen.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdStkOpen.Rows.Add();
                        GrdStkOpen.Rows[i].Cells[0].Value = DT.Rows[i]["MainGroup"].ToString();
                        GrdStkOpen.Rows[i].Cells[1].Value = SW.SWGetTblFld("MainGroupName", "Tbl_MainGroup", "MainGroupCode",DT.Rows[i]["MainGroup"].ToString(), "", "", "", "");
                        GrdStkOpen.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdStkOpen.Rows[i].Cells[3].Value = DT.Rows[i]["itemName"].ToString();
                       
                        GrdStkOpen.Rows[i].Cells[6].Value = DT.Rows[i]["ActualQty"].ToString();
                        GrdStkOpen.Rows[i].Cells[7].Value = DT.Rows[i]["StockQty"].ToString();
                        GrdStkOpen.Rows[i].Cells[8].Value = DT.Rows[i]["DiffQty"].ToString();
                        GrdStkOpen.Rows[i].Cells[9].Value = DT.Rows[i]["Uom"].ToString();
                        GrdStkOpen.Rows[i].Cells[13].Value = DT.Rows[i]["JobcardNo"].ToString();
                        GrdStkOpen.Rows[i].Cells[14].Value = DT.Rows[i]["RetItemCode"].ToString();
                        GrdStkOpen.Rows[i].Cells[15].Value = DT.Rows[i]["RetItemName"].ToString();
                        GrdStkOpen.Rows[i].Cells[4].Value = SW.SWGet_NameTwo("OpCode", "Tbl_FlowprocessDt", "ItemCode", DT.Rows[i]["ItemCode"].ToString(), "RetItemCode", DT.Rows[i]["RetItemCode"].ToString());
                        GrdStkOpen.Rows[i].Cells[5].Value = SW.SWGetTblFld("OperationName", "Tbl_Operation", "OperationCode", Convert.ToString(GrdStkOpen.Rows[i].Cells[4].Value), "", "", "", "");
                        GrdStkOpen.Rows[i].Cells[17].Value = DT.Rows[i]["Rate"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void DisplayAllitem()
        {
            try
            {
                DataTable DT = new DataTable();
                DT = BL.OpeningStockSelectDt("AllItem", cboType.Text, "", TxtLocationCode.Text,"","");
                int row = DT.Rows.Count;
                if (row > 0)
                {
                    GrdStkOpen.Rows.Clear();
                    for (int i = 0; i < row; i++)
                    {
                        GrdStkOpen.Rows.Add();
                        GrdStkOpen.Rows[i].Cells[0].Value = DT.Rows[i]["MainGroupCode"].ToString();
                        GrdStkOpen.Rows[i].Cells[1].Value = SW.SWGetTblFld("MainGroupName", "Tbl_MainGroup", "MainGroupCode", DT.Rows[i]["MainGroupCode"].ToString(), "", "", "", "");
                        GrdStkOpen.Rows[i].Cells[2].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdStkOpen.Rows[i].Cells[3].Value = DT.Rows[i]["ItemName"].ToString();
                        if (cboType.Text == "WIP")
                        {
                            GrdStkOpen.Rows[i].Cells[4].Value = DT.Rows[i]["OperationCode"].ToString();
                            GrdStkOpen.Rows[i].Cells[5].Value = DT.Rows[i]["OperationName"].ToString();
                            GrdStkOpen.Rows[i].Cells[13].Value = TxtLocationCode.Text + "-" + TxtEntNo.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccYear.Text;
                            GrdStkOpen.Rows[i].Cells[14].Value = DT.Rows[i]["RetitemCode"].ToString();
                            GrdStkOpen.Rows[i].Cells[15].Value = DT.Rows[i]["RetItemName"].ToString();

                        }
                        else
                        {
                            GrdStkOpen.Rows[i].Cells[4].Value = "";
                            GrdStkOpen.Rows[i].Cells[5].Value = "";
                            GrdStkOpen.Rows[i].Cells[13].Value = "";
                            GrdStkOpen.Rows[i].Cells[14].Value = "";
                            GrdStkOpen.Rows[i].Cells[15].Value = "";

                        }

                        GrdStkOpen.Rows[i].Cells[6].Value = DT.Rows[i]["ActualQty"].ToString();
                        GrdStkOpen.Rows[i].Cells[7].Value = DT.Rows[i]["PhysicalQty"].ToString();
                        GrdStkOpen.Rows[i].Cells[8].Value = DT.Rows[i]["DiffQty"].ToString();
                        GrdStkOpen.Rows[i].Cells[9].Value = DT.Rows[i]["Uom"].ToString();

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplaySerialNo(String EntryNo, String Type,String LocCode)
        {
            try
            {
                Type = "SelectSlNo";
                DtData1 = BL.OpeningStockSelectDt(Type, EntryNo, TxtAccYear.Text, LocCode,"","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }



        public void DisplaySerialMain(String EntryNo, String Type, String LocCode)
        {
            try
            {
                Type = "SelectSlNoMain";
                DtData2 = BL.OpeningStockSelectDt(Type, EntryNo, TxtAccYear.Text, LocCode,"","");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockopening_Activated(object sender, EventArgs e)
        {

        }

        private void FrmStockopening_Load(object sender, EventArgs e)
        {



            CodeGen();
            SW.SWGridColor(GrdType);
            SW.SWRowHeaderNo(GrdType);
            SW.SWGridColor(GrdStkOpen);
            SW.SWRowHeaderNo(GrdStkOpen);

            SW.SWGridColor(GrdOpenSerialNo);
            SW.SWRowHeaderNo(GrdOpenSerialNo);

            SW.SWGridColor(GrdStkOpen);
            SW.SWRowHeaderNo(GrdStkOpen);

            //SW.SWGridColor(GrdSlNo);
            SW.SWRowHeaderNo(GrdSlNo);

            GrdOpenSerialNo.EnableHeadersVisualStyles = false;
            GrdOpenSerialNo.TopLeftHeaderCell.Value = "SI No";
            GrdOpenSerialNo.DefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Regular, GraphicsUnit.Point);
            GrdOpenSerialNo.ColumnHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);
            GrdOpenSerialNo.RowHeadersDefaultCellStyle.Font = new Font("Calibri", 11.25F, FontStyle.Bold, GraphicsUnit.Point);


            SW.SWFormColor(this);
            SW.SetFunctionalrights("Stores", "Item Wise Opening");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            TxtLocationCode.Focus();
        



            //DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("BatchNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData1.Columns.Add(new DataColumn("BatchQty", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SerialNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("BSlNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData1.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));
            


            //DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("BatchNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            DtData2.Columns.Add(new DataColumn("StartingNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("EndingNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));
            DtData2.Columns.Add(new DataColumn("MfgLocationCode", typeof(string)));

            DtData7.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData7.Columns.Add(new DataColumn("LotQty", typeof(double)));
            DtData7.Columns.Add(new DataColumn("LotNo", typeof(String)));
            DtData7.Columns.Add(new DataColumn("BarCode", typeof(String)));
            DtData7.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            LotSerialNoGeneration();


            DtData72.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData72.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData72.Columns.Add(new DataColumn("CutBitItemCode", typeof(string)));
            DtData72.Columns.Add(new DataColumn("Length", typeof(string)));
            DtData72.Columns.Add(new DataColumn("Width", typeof(string)));
            DtData72.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData72.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            DtData72.Columns.Add(new DataColumn("SlNo", typeof(int)));
            DtData72.Columns.Add(new DataColumn("RowNo", typeof(int)));

        }

        private void FrmStockopening_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                if (e.CloseReason == CloseReason.TaskManagerClosing)
                {
                    
                    Environment.Exit(0);
                }
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "Item Wise Opening");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmStockopening_KeyPress(object sender, KeyPressEventArgs e)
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



        private void GrdStkOpen_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (cboType.Text != "")
                {
                    if (cboType.Text != "WIP")
                    {
                        if (GrdStkOpen.CurrentCell.ColumnIndex == 0)
                        {
                            Callsearch("Item");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        if (TxtLocationCode.Text != "")
                        {
                            if (GrdStkOpen.CurrentCell.ColumnIndex == 0)
                            {
                                Callsearch("WipItem");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Location", SW.strCompanyName);
                            return;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Type",SW.strCompanyName);
                    return;
                }
                  
                
                  
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkOpen_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
              //  GrdCodeGen();

                        if (e.KeyCode == Keys.Enter)
                        {
                            e.SuppressKeyPress = true;
                            SW.SWGridLastColRowGen(GrdStkOpen, 0, 13);
                        }

                        if (e.KeyCode == Keys.F1)
                        {
                            if (cboType.Text != "")
                            {
                                if (cboType.Text != "WIP")
                                {
                                    if (GrdStkOpen.CurrentCell.ColumnIndex == 0)
                                    {
                                        Callsearch("Item");
                                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                                        FrmV.Show(this);
                                    }
                                }
                                else
                                {
                                    if (TxtLocationCode.Text != "")
                                    {
                                        if (GrdStkOpen.CurrentCell.ColumnIndex == 0)
                                        {
                                            Callsearch("WipItem");
                                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                                            FrmV.Show(this);
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show("Please select the Location", SW.strCompanyName);
                                        return;
                                    }

                                }
                            }
                            else
                            {
                                MessageBox.Show("Please select the Type", SW.strCompanyName);
                                return;
                            }
                         
                        }
                 
                    if (e.KeyCode == Keys.F2)
                    {

                        string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                        int j = 0;
                        j = DtData2.Rows.Count;
                        if ((j > 0))
                        {
                            while ((j > 0))
                            {
                                string ItemCode = Convert.ToString(GrdStkOpen.CurrentRow.Cells[0].Value);
                                if ((DtData2.Rows[j - 1]["EntryNo"].ToString() == InvNo && DtData2.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                                {
                                    DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                                }
                                j -= 1;
                            }
                        }


                        
                        j = 0;
                        j = DtData1.Rows.Count;
                        if ((j > 0))
                        {
                            while ((j > 0))
                            {
                                string ItemCode = Convert.ToString(GrdStkOpen.CurrentRow.Cells[0].Value);

                                if ((DtData1.Rows[j - 1]["EntryNo"].ToString() == InvNo && DtData1.Rows[j - 1]["ItemCode"].ToString() == ItemCode))
                                {
                                    DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                                }
                                j -= 1;
                            }
                        }


                        SW.STRowDelete(GrdStkOpen);
                    }
                    if (e.KeyCode == Keys.F3)
                    {
                        DataGridViewRow DataGrid = new DataGridViewRow();
                        GrdStkOpen.Rows.Insert(GrdStkOpen.CurrentRow.Index, DataGrid);
                    }
                    SW.SWRowHeaderNo(GrdStkOpen);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkOpen_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdStkOpen);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdStkOpen_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdStkOpen);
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
        private void FillCutBitInnerGrid(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdStkOpen.Rows[GrdStkOpen.CurrentRow.Index].Cells[2].Value) != String.Empty)
                {

                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData72")
                    {
                        GrdCutBit.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData72.Rows[inti]["ItemCode"].ToString() == TxtCutBitItemCode.Text))
                            {
                                GrdCutBit.Rows.Add();
                                GrdCutBit.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["CutBitItemCode"].ToString();
                                GrdCutBit.Rows[intr].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DataTab.Rows[inti]["CutBitItemCode"].ToString());
                                GrdCutBit.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdCutBit.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Width"].ToString();
                                //GrdCutBit.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["StockQty"].ToString();
                                GrdCutBit.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdCutBit.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["StockQty"].ToString();
                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdCutBit);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void GrdStkOpen_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

            try
            {
                DataTable DtSlNo = new DataTable();
                
                if (!string.IsNullOrEmpty(Convert.ToString(GrdStkOpen.CurrentRow.Cells[0].Value)))
                {
                    if (GrdStkOpen.CurrentCell.ColumnIndex == 8)
                    {

                        string MainCode = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);
                        string ItemType = Convert.ToString(SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", MainCode, "", "", "", ""));

                        if (ItemType=="Yes")
                        {

                        TxtItemCode.Text = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);
                        TxtItemName.Text = Convert.ToString(GrdStkOpen.CurrentRow.Cells[3].Value);
                        TxtSlQty.Text = Convert.ToString(GrdStkOpen.CurrentRow.Cells[7].Value);

                        PnlSlNo.Visible = true;
                        PnlSlNo.BringToFront();
                        GrdSlNo.Rows.Clear();
                        GrdOpenSerialNo.Rows.Clear();

                        //if (DtData2.Rows.Count >= 1)
                        //{
                        //    FillSerialNoGridMain(DtData2, "DtData2");
                        //}

                        #region Auto SerialNo

                        if (StrAction == "Update")
                        {

                            if (DtData2.Rows.Count >= 1)
                            {
                                FillSerialNoGridMain(DtData2, "DtData2");
                            }
                        }

                        else
                        {
                            DtSlNo.Rows.Clear();
                            GrdOpenSerialNo.Rows.Clear();
                            //DtSlNo = BL.SelectFGList(TxtLocationCode.Text, TxtItemCode.Text);
                            DtSlNo = BL.SelectFGListTesting(TxtLocationCode.Text, TxtItemCode.Text);
                            if (DtSlNo.Rows.Count > 0)
                            {
                                for (int i = 0; i < DtSlNo.Rows.Count; i++)
                                {
                                    GrdOpenSerialNo.Rows.Add();
                                    GrdOpenSerialNo.Rows[i].Cells[0].Value = DtSlNo.Rows[i]["Mfdpfx"].ToString();
                                    GrdOpenSerialNo.Rows[i].Cells[1].Value = DtSlNo.Rows[i]["BatchPfx"].ToString();
                                    GrdOpenSerialNo.Rows[i].Cells[2].Value = DtSlNo.Rows[i]["StartNo"].ToString();
                                    GrdOpenSerialNo.Rows[i].Cells[3].Value = DtSlNo.Rows[i]["StartEnd"].ToString();
                                }

                                TotalSerialNo();
                            }
                        }


#endregion


                        }
                       
                    }
                    
                }
                if (GrdStkOpen.CurrentCell.ColumnIndex == 16)
                {
                    if (Convert.ToDouble(GrdStkOpen.CurrentRow.Cells[7].Value) !=0.00)
                    {
                        LotNoRequired();
                    }
                    else
                    {
                        MessageBox.Show("Physical Quantity should not be empty",SW.strCompanyName,MessageBoxButtons.OK,MessageBoxIcon.Error);
                        return;
                    }
                }
                if (GrdStkOpen.CurrentCell.ColumnIndex == 18)
                {
                    string Category = SW.SWGet_Name("Category", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdStkOpen.Rows[GrdStkOpen.CurrentRow.Index].Cells[2].Value));
                    if (Category == "Cut Bit")
                    {
                        if (Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value) != "" && Convert.ToDouble(GrdStkOpen.CurrentRow.Cells[7].Value) > 0)
                        {
                            GrpCutBit.BringToFront();
                            GrpMain.Visible = false;
                            PnlSlNo.Visible = false;
                            GrpCutBit.Visible = true;
                            TxtCutBitItemCode.Text = Convert.ToString(GrdStkOpen.Rows[GrdStkOpen.CurrentRow.Index].Cells[2].Value);
                            TxtCutBitItemName.Text = Convert.ToString(GrdStkOpen.Rows[GrdStkOpen.CurrentRow.Index].Cells[3].Value);
                            TxtCutBitReqQty.Text = Convert.ToString(GrdStkOpen.Rows[GrdStkOpen.CurrentRow.Index].Cells[7].Value);

                            if (DtData72.Rows.Count > 0)
                            {
                                FillCutBitInnerGrid(DtData72, "DtData72");
                            }
                            else
                            {

                                //    DataTable dt = new DataTable();

                                //    //dt = BL.OpeningStockSelectDt("SelectCutBit", "", TxtAccYear.Text, LocCode, "", "");
                                //    dt = BL.ShearingReqSelect("SelectCutBit", TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim(), "", "", "", "", "");
                                //    //dt = BL.ShearingReqSelect("SelectCutBit", TxtE, "", "", "", "", "");
                                //    if (dt.Rows.Count > 0)
                                //    {
                                //        GrdCutBit.Rows.Clear();
                                //        int i = 0;
                                //        while (i < dt.Rows.Count)
                                //        {
                                //            GrdCutBit.Rows.Add();
                                //            GrdCutBit.Rows[i].Cells[0].Value = dt.Rows[i]["ItemCode"].ToString();
                                //            GrdCutBit.Rows[i].Cells[1].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", dt.Rows[i]["ItemCode"].ToString());
                                //            GrdCutBit.Rows[i].Cells[2].Value = dt.Rows[i]["Length"].ToString();
                                //            GrdCutBit.Rows[i].Cells[3].Value = dt.Rows[i]["Width"].ToString();
                                //            GrdCutBit.Rows[i].Cells[5].Value = dt.Rows[i]["Quantity"].ToString();
                                //            i += 1;
                                //        }
                                //        SW.SWRowHeaderNo(GrdCutBit);
                                //    }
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

        public void LotNoRequired()
        {

            string a = SW.SWGet_Name("LotNoRequired", "Tbl_ItemHd", "ItemCode", Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value));
            if (a == "Yes")
            {
                // if(Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)=SW.SWGet_Name("LotNoRequired","Tbl_ItemHd","ItemCode",Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value));
                // if (GrdSupGrn.CurrentCell.ColumnIndex == 9)
                {

                    PnlLot.Visible = true;
                    PnlLot.BringToFront();
                    TxtLotItemCode.Text = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);
                    TxtlotItemName.Text = Convert.ToString(GrdStkOpen.CurrentRow.Cells[3].Value);
                    TxtLotQty.Text = Convert.ToString(GrdStkOpen.CurrentRow.Cells[7].Value);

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


        private void FillLotGrid(DataTable DataTab7, string st)
        {
            try
            {
                if (Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value) != string.Empty)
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
                            if ((DtData7.Rows[intj - 1]["EntryNo"].ToString() == TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData7.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value)))
                            //if ((DtData7.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()))
                            {
                                GrdLot.Rows.Add();
                                GrdLot.Rows[intr].Cells[0].Value = DataTab7.Rows[inti]["LotQty"].ToString();
                                GrdLot.Rows[intr].Cells[1].Value = DataTab7.Rows[inti]["LotNo"].ToString();
                                GrdLot.Rows[intr].Cells[2].Value = DataTab7.Rows[inti]["BarCode"].ToString();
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

        private void FillSerialNoGrid(DataTable DataTab, string st)
        {
            try
            {
                if (GrdStkOpen.CurrentRow.Cells[2].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdSlNo.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData1.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text+""+TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData1.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value)))
                            {
                                GrdSlNo.Rows.Add();
                                GrdSlNo.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                GrdSlNo.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                                GrdSlNo.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["BatchQty"].ToString();
                                GrdSlNo.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["SerielNo"].ToString();
                                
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

        private void FillSerialNoGridMain(DataTable DataTab, string st)
        {
            try
            {
                if (GrdStkOpen.CurrentRow.Cells[2].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdOpenSerialNo.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData2.Rows[inti]["EntryNo"].ToString() == TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value)))
                            {
                                GrdOpenSerialNo.Rows.Add();
                                GrdOpenSerialNo.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MfgLocationCode"].ToString();
                                GrdOpenSerialNo.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["BatchNo"].ToString();
                                GrdOpenSerialNo.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["StartingNo"].ToString();
                                GrdOpenSerialNo.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["EndingNo"].ToString();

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




        private void GenerateSerialNo(String Location,String BatchNo,double StartingNo,double EndingNo)
        {
            try
            {

                double RangeCount = 0;
                int RowCount = 0;
                
                RangeCount = (Convert.ToDouble(EndingNo) - Convert.ToDouble(StartingNo)) + 1;
                RowCount = GrdSlNo.RowCount;


                if (RowCount == 0)
                {
                    GrdSlNo.Rows.Clear();
                }
                int i = 0;
                if (RangeCount > 0)
                {
                    while (i < RangeCount)
                    {
                        RowCount = GrdSlNo.RowCount;
                        GrdSlNo.Rows.Add();
                        GrdSlNo.Rows[RowCount - 1].Cells[0].Value = Convert.ToString(Location);
                        GrdSlNo.Rows[RowCount - 1].Cells[1].Value = Convert.ToString(BatchNo);
                        GrdSlNo.Rows[RowCount - 1].Cells[2].Value = "1";
                        GrdSlNo.Rows[RowCount - 1].Cells[3].Value = Convert.ToString(Location) + "-" + BatchNo + "-" + (Convert.ToDouble(StartingNo) + Convert.ToDouble(i));
                        GrdSlNo.Rows[RowCount - 1].Cells[4].Value = (Convert.ToDouble(StartingNo) + Convert.ToInt16(i));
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



        private void TotalSerialNo()
        {
            try
            {


                double RangeCount = 0;
                double StartNo = 0, EndNo = 0, TotalCount = 0;
                string PreFix = "";
                for (int i = 0; i < GrdOpenSerialNo.Rows.Count - 1; i++)
                {


                    PreFix = Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[1].Value);
                    if (Convert.ToString(GrdOpenSerialNo.Rows[i].Cells[1].Value) != "")
                    {
                        if (Convert.ToInt16(PreFix.Length) != 6)
                        {
                            MessageBox.Show("Batch Prefix Should Be Must 6 Digit", SW.strCompanyName);
                            GrdOpenSerialNo.Rows[i].Cells[1].Value = "";
                            return;
                        }
                    }
                    StartNo = Convert.ToDouble(GrdOpenSerialNo.Rows[i].Cells[2].Value);
                    EndNo = Convert.ToDouble(GrdOpenSerialNo.Rows[i].Cells[3].Value);
                    RangeCount = (Convert.ToDouble(EndNo) - Convert.ToDouble(StartNo)) + 1;
                    TotalCount = TotalCount + RangeCount;
                }

                TxtTotalQty.Text = TotalCount.ToString();


                if (TxtTotalQty.Text == "")
                {
                    TxtTotalQty.Text = "0.0";

                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            
        }


        private void GrdOpenSerialNo_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {


                if (GrdOpenSerialNo.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("BatchLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                    FrmV.Show(this);
                }



            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenSerialNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdOpenSerialNo, 0, 13);
                }

                if (e.KeyCode == Keys.F1)
                {

                    if (GrdOpenSerialNo.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BatchLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                        FrmV.Show(this);
                    }

                }


                if (GrdOpenSerialNo.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }



                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdOpenSerialNo);

                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdOpenSerialNo.Rows.Insert(GrdOpenSerialNo.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdOpenSerialNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenSerialNo_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOpenSerialNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenSerialNo_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdOpenSerialNo);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenSerialNo_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdOpenSerialNo.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenSerialNo_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (GrdOpenSerialNo.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOpenSerialNo_CellValidated(object sender, DataGridViewCellEventArgs e)
        {

            try
            {

                if (GrdOpenSerialNo.CurrentCell.ColumnIndex > 1)
                {
                    TotalSerialNo();
                }
            }
            catch (Exception ex)
            {

                MessageBox.Show(ex.Message.ToString());
            }

        }



        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string MainCode="",ItemType;
           // double OpenQty = 0;
            bool StrFlag = true;

            for (int i=0;i<GrdStkOpen.Rows.Count-1;i++)
            {
                MainCode=Convert.ToString(GrdStkOpen.Rows[i].Cells[0].Value);
                ItemType=Convert.ToString(SW.SWGetTblFld("SerialNoApplicable","Tbl_ItemHd","ItemCode",MainCode,"","","",""));


                if (ItemType.ToUpper() == "YES")
                {
                     StrFlag = false;
                    
                    if (DtData1.Rows.Count > 0)
                    {

                        if ((DtData1.Rows[0]["EntryNo"].ToString() == Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text) & (DtData1.Rows[0]["ItemCode"].ToString() == MainCode)))
                        {
                            StrFlag = true;
                            goto End;
                        }
                        else
                        {

                            MessageBox.Show("This Item Serial No Should Be Must -->'" + MainCode + "' ", SW.strCompanyName); 
                            StrFlag = false;
                            goto End;
                        }
                    }
               
                }

            
            }

        End:
            return StrFlag;
        
        }

        private void LblHp1_Click(object sender, EventArgs e)
        {

        }

        //private void GrdCodeGen()
        //{
        //    try
        //    {
        //        if (TxtLocationCode.Text != "")
        //        {
        //            if (GrdStkOpen.CurrentCell.ColumnIndex == 0 || GrdStkOpen.CurrentCell.ColumnIndex == 1)
        //            {
        //                if (GrdStkOpen.RowCount > 0)
        //                {
        //                    for (int i = 0; i < GrdStkOpen.RowCount; i++)
        //                    {
        //                        GrdStkOpen.Rows[i].Cells[11].Value = TxtLocationCode.Text + "-" + TxtEntNo.Text + "-" + Convert.ToString(i + 1) + "/" + TxtAccYear.Text;
        //                    }
        //                }
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}

        private void GrdStkOpen_CellEnter(object sender, DataGridViewCellEventArgs e)
        {

            if ((GrdStkOpen.CurrentCell.ColumnIndex == 7 || GrdStkOpen.CurrentCell.ColumnIndex == 8) &&  BtnSubmit.Text == "&Submit")
            {
                DiffQty();
            }
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
        }

        private void GrdStkOpen_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
        {
            
        }

        private void GrdStkOpen_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {

        
        }



        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


            for (int i = 0; i < GrdStkOpen.RowCount - 1; i++)
            {
               if (Convert.ToDouble(GrdStkOpen.Rows[i].Cells[7].Value)>0)
                {
                    DRow1 = DTMain.NewRow();
                    DRow1["ItemCode"] = Convert.ToString(GrdStkOpen.Rows[i].Cells[2].Value);
                    DRow1["ReceivedQty"] = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[7].Value);
                    DTMain.Rows.Add(DRow1);
                }
            }


            DataSet DS = new DataSet();
            DS = BL.CheckInwardInnerQty("", DTMain, DtData1, DtData2, "InnerChk");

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

        private void cboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnAllItem_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit" && cboType.Text!="" )
            {

                ////if (SW.ChkRecordsThree("Tbl_ItemOpenStkHd", "AccYear", TxtAccYear.Text, "ItemType", cboType.Text, "LocationCode", TxtLocationCode.Text) > 0)
                ////{
                ////    MessageBox.Show("AlreadyFinished", SW.strCompanyName);
                ////    return;
                ////}
               
             //   DisplayAllitem();
              //  MessageBox.Show("Process Completed Successfully", SW.strCompanyName);

                if (!string.IsNullOrEmpty(txtfileupload.Text)) // Ensure file path is given
                {
                    FillGridWithExcelData(txtfileupload.Text);
                }
                else
                {
                    MessageBox.Show("Please browse and select an Excel file.");
                }
            
            }
        }
        private void FillGridWithExcelData(string filePath)
        {
            string sheetName = "Opening Stock Details"; // Change if needed
            DataTable dtExcel = LoadExcelToDataTable(filePath, sheetName);

            if (dtExcel != null && dtExcel.Rows.Count > 0)
            {
                // Ensure DataGridView has columns matching Excel column names
                GrdStkOpen.Rows.Clear();

                foreach (DataRow row in dtExcel.Rows)
                {
                    int rowIndex = GrdStkOpen.Rows.Add(); // Add new row to DataGridView

                    // Dynamically assign values based on column names
                    String MainGroupCode;
                    GrdStkOpen.Rows[rowIndex].Cells["GroupCode"].Value = SW.SWGet_Name("MainGroup", "Tbl_Itemhd", "itemcode", row["ItemCode"].ToString());
                    MainGroupCode = SW.SWGet_Name("MainGroup", "Tbl_Itemhd", "itemcode", row["ItemCode"].ToString());
                    GrdStkOpen.Rows[rowIndex].Cells["GroupName"].Value = SW.SWGet_Name("MainGroupName", "Tbl_MainGroup", "MainGroupCode", MainGroupCode);
                    GrdStkOpen.Rows[rowIndex].Cells["ItemCode"].Value = row["ItemCode"].ToString();
                    GrdStkOpen.Rows[rowIndex].Cells["ItemName"].Value = row["ItemName"].ToString();
                    GrdStkOpen.Rows[rowIndex].Cells["ActStock"].Value = "0.00";
                    GrdStkOpen.Rows[rowIndex].Cells["PhysicalStock"].Value = row["PhysicalStock"].ToString();
                    GrdStkOpen.Rows[rowIndex].Cells["UOM"].Value = SW.SWGet_Name("UOM", "Tbl_Itemhd", "itemcode", row["ItemCode"].ToString());
                    GrdStkOpen.Rows[rowIndex].Cells["Rate"].Value = "1.00";

                }
            }
            else
            {
                MessageBox.Show("No data found in the Excel file.");
            }
        }

        private DataTable LoadExcelToDataTable(string filePath, string sheetName)
        {
            DataTable dt = new DataTable();
            string fileExt = Path.GetExtension(filePath);

            // Choose correct OLEDB connection based on file type
            string connString = fileExt.ToLower() == ".xls"
                ? "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + filePath + ";Extended Properties='Excel 8.0;HDR=YES;IMEX=1;'"
                : "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + filePath + ";Extended Properties='Excel 12.0 Xml;HDR=YES;IMEX=1;'";

            using (OleDbConnection conn = new OleDbConnection(connString))
            {
                try
                {
                    conn.Open();
                    string query = string.Format("SELECT * FROM [{0}$]", sheetName); // ✅ Fix: Use string.Format()
                    OleDbDataAdapter da = new OleDbDataAdapter(query, conn);
                    da.Fill(dt);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error reading Excel: " + ex.Message);
                    return null;
                }
            }
            return dt;
        }
        private void DiffQty()
        {

            double StockQty = 0, PhysicalQty = 0;
            if(string.IsNullOrEmpty(Convert.ToString(GrdStkOpen.CurrentRow.Cells[6].Value)))
            {
                GrdStkOpen.CurrentRow.Cells[6].Value = "0.0";
            }
            if (string.IsNullOrEmpty(Convert.ToString(GrdStkOpen.CurrentRow.Cells[7].Value)))
            {
                GrdStkOpen.CurrentRow.Cells[7].Value = "0.0";
            }
            StockQty = Convert.ToDouble(GrdStkOpen.CurrentRow.Cells[6].Value);
            PhysicalQty = Convert.ToDouble(GrdStkOpen.CurrentRow.Cells[7].Value);
            GrdStkOpen.CurrentRow.Cells[8].Value = StockQty - PhysicalQty;
        }


        private void OverAllDiffQty()
        {
            for (int i = 0; i < GrdStkOpen.Rows.Count; i++)
            {

                double StockQty = 0, PhysicalQty = 0;
                StockQty = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[6].Value);
                PhysicalQty = Convert.ToDouble(GrdStkOpen.Rows[i].Cells[7].Value);
                GrdStkOpen.CurrentRow.Cells[8].Value = StockQty - PhysicalQty;
            }
        }

        private void GrdStkOpen_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if ((GrdStkOpen.CurrentCell.ColumnIndex == 7 || GrdStkOpen.CurrentCell.ColumnIndex == 8) && BtnSubmit.Text == "&Submit")
            {
                DiffQty();
            }
        }

        private void GrdStkOpen_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if ((GrdStkOpen.CurrentCell.ColumnIndex == 7 || GrdStkOpen.CurrentCell.ColumnIndex == 8) && BtnSubmit.Text == "&Submit")
            {
                DiffQty();
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            try
            {
                if (txtfileupload.Text == "")
                {
                    MessageBox.Show("Pls Browse the File to Upload", SW.strCompanyName);
                    progressBar1.Visible = true;
                }
                else
                {
                    ImportExcelDatas(txtfileupload.Text);
                    progressBar1.Value = 0;
                    progressBar1.Visible = true;
                    progressBar1.Maximum = 10000;
                    progressBar1.Step = 1;
                    for (int j = 0; j < 10000; j++)
                    {
                        progressBar1.PerformStep();
                    }
                    MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
                    progressBar1.Visible = false;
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


        public void ImportExcelDatas(string excelfilepath)
        {
            string myexceldataquery = "";
            string ssqltabletemp = "Tbl_ItemUpload";
            if (cboType.Text == "WIP")
            {
                 myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
            }
            else
            {
                 myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            }
            //string myexceldataquery = "select ItemCode,ItemName,Quantity,OperationCode,OperationName from [Sheet1$]";
           // string myexceldataquery = "select ItemCode,ItemName,Quantity from [Sheet1$]";
            try
            {
                string sexcelconnectionstring = @"provider=Microsoft.ACE.OLEDB.12.0;data source=" + excelfilepath + ";extended properties=" + "\"Excel 12.0 Xml;hdr=YES;IMEX=1\"";
                string sclearsql = "delete from " + ssqltabletemp;
                SqlConnection sqlconn = SW.SwotConnection();
                SqlCommand sqlcmd = new SqlCommand(sclearsql, sqlconn);
                sqlconn.Open();
                sqlcmd.ExecuteNonQuery();
                DataTable dtExcel = new DataTable();
                OleDbConnection oledbconn = new OleDbConnection(sexcelconnectionstring);
                OleDbDataAdapter dataAdapter = new OleDbDataAdapter(myexceldataquery, oledbconn);
                dataAdapter.Fill(dtExcel);
                SqlBulkCopy bulkcopy = new SqlBulkCopy(sqlconn);
                bulkcopy.DestinationTableName = ssqltabletemp;
                bulkcopy.WriteToServer(dtExcel);
              
                oledbconn.Close();
                sqlconn.Close();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {

            try
            {
                if (cboType.Text!="")
                {
                    

                        //DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                        //if (result == DialogResult.OK) // Test result.
                        //{
                        //    txtfileupload.Text = "";
                        //    string file = openFileDialog1.FileName;
                        //    String filename = DialogResult.ToString();
                        //    var excelApp = new Excel.Application();
                        //    excelApp.Visible = true;
                        //    txtfileupload.Text = file;
                        //    excelApp.Workbooks.Open(txtfileupload.Text);
                        //}
                    OpenFileDialog ofd = new OpenFileDialog();
                    ofd.Filter = "Excel Files (*.xls;*.xlsx)|*.xls;*.xlsx";

                    if (ofd.ShowDialog() == DialogResult.OK)
                    {
                        txtfileupload.Text = ofd.FileName; // Show file path in TextBox
                    }

                }
                else
                {
                    MessageBox.Show("Select  Item Type", SW.strCompanyName);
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

        private void Btndownload_Click(object sender, EventArgs e)
        {
            //if (cboType.Text != "")
            //{
               
            //    //if (cboType.Text != "WIP")
            //    //{
            //    //    GridTrade.Rows = 1;
            //    //    GridTrade.Cols = 3;
            //    //    GridTrade.FixedCols = 3;
            //    //    GridTrade[0, 0] = "ItemCode";
            //    //    GridTrade[0, 1] = "ItemName";
            //    //    GridTrade[0, 2] = "Quantity";
            //    //    GridTrade.set_ColWidth(0, 150);
            //    //    GridTrade.set_ColWidth(1, 200);
            //    //    GridTrade.set_ColWidth(2, 150);
            //    //}
            //    //else
            //    //{
            //    //    GridTrade.Rows = 1;
            //    //    GridTrade.Cols = 5;
            //    //    GridTrade.FixedCols = 5;
            //    //    GridTrade[0, 0] = "ItemCode";
            //    //    GridTrade[0, 1] = "ItemName";
            //    //    GridTrade[0, 2] = "OperationCode";
            //    //    GridTrade[0, 3] = "OperationName";
            //    //    GridTrade[0, 4] = "Quantity";
            //    //    GridTrade.set_ColWidth(0, 150);
            //    //    GridTrade.set_ColWidth(1, 200);
            //    //    GridTrade.set_ColWidth(2, 150);
            //    //    GridTrade.set_ColWidth(3, 200);
            //    //    GridTrade.set_ColWidth(4, 100);
            //    //}
             
            //        GridTrade.Rows = 1;
            //        GridTrade.Cols = 6;
            //        GridTrade.FixedCols = 6;
            //        GridTrade[0, 0] = "GroupCode";
            //        GridTrade[0, 1] = "GroupName";
            //        GridTrade[0, 2] = "ItemCode";
            //        GridTrade[0, 3] = "ItemName";
            //        GridTrade[0, 4] = "ActualStock";
            //        GridTrade[0, 5] = "Uom";
            //        GridTrade.set_ColWidth(0, 150);
            //        GridTrade.set_ColWidth(1, 200);
            //        GridTrade.set_ColWidth(2, 150);
            //        GridTrade.set_ColWidth(3, 200);
            //        GridTrade.set_ColWidth(4, 100);
            //        GridTrade.set_ColWidth(5, 100);
                


            //    GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpFontBold, GridTrade.Rows - 1, 0, GridTrade.Rows - 1, GridTrade.Cols - 1, true);
            //    GridTrade.set_Cell(C1.Win.C1FlexGrid.Classic.CellPropertySettings.flexcpAlignment, 0, 0, 0, GridTrade.Cols - 1, C1.Win.C1FlexGrid.Classic.AlignmentSettings.flexAlignCenterCenter);
            //    GridTrade.OutlineCol = 0;

            //    SaveFileDialog sfd = new SaveFileDialog();
            //    sfd.Filter = "Excel (*.xls)|*.xls";

            //    if (sfd.ShowDialog() == DialogResult.OK)
            //    {
            //        GridTrade.SaveExcel(sfd.FileName, FileFlags.IncludeFixedCells);
            //        System.Diagnostics.Process.Start(sfd.FileName);
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("Please select the Type",SW.strCompanyName);
            //    return;
            //}
            //if (cboType.Text != "")
            //{
            //    SaveFileDialog sfd = new SaveFileDialog();
            //    sfd.Filter = "Excel (*.xls)|*.xls";
            //    DataTable dtExcel = new DataTable();

            //    if (sfd.ShowDialog() == DialogResult.OK)
            //    {
            //        string filePath = sfd.FileName;

            //        // Initialize Excel Application
            //        Microsoft.Office.Interop.Excel.Application xlApp = new Microsoft.Office.Interop.Excel.Application();
            //        Microsoft.Office.Interop.Excel.Workbook xlWorkbook = xlApp.Workbooks.Add();

            //        // First Sheet
            //        Microsoft.Office.Interop.Excel.Worksheet xlWorksheet1 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets[1];
            //        xlWorksheet1.Name = "Opening Stock Details";

            //        // Headers for first sheet
            //        string[] headers1 = { "GroupCode", "GroupName", "ItemCode", "ItemName", "ActualStock", "Uom" };
            //        for (int i = 0; i < headers1.Length; i++)
            //        {
            //            xlWorksheet1.Cells[1, i + 1] = headers1[i];
            //            xlWorksheet1.Cells[1, i + 1].Font.Bold = true;
            //        }

            //        // Second Sheet
            //        Microsoft.Office.Interop.Excel.Worksheet xlWorksheet2 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
            //        xlWorksheet2.Name = "Item Master Details";

            //        // Headers for second sheet
            //        string[] headers2 = { "ItemCode", "ItemName" };
            //        for (int i = 0; i < headers2.Length; i++)
            //        {
            //            xlWorksheet2.Cells[1, i + 1] = headers2[i];
            //            xlWorksheet2.Cells[1, i + 1].Font.Bold = true;
            //        }
            //        dtExcel = BL.OpeningStockSelectDt("ItemDetails", "", "", "", "", "");
            //        // Save and Open Excel
            //        xlWorkbook.SaveAs(filePath);
            //        xlWorkbook.Close();
            //        xlApp.Quit();

            //        // Open the Excel file automatically
            //        System.Diagnostics.Process.Start(filePath);
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("Please select the Type", SW.strCompanyName);
            //    return;
            //}
            if (cboType.Text != "")
            {
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.Filter = "Excel (*.xls)|*.xls";
                DataTable dtExcel = new DataTable();

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    string filePath = sfd.FileName;

                    // Initialize Excel Application
                    Microsoft.Office.Interop.Excel.Application xlApp = new Microsoft.Office.Interop.Excel.Application();
                    Microsoft.Office.Interop.Excel.Workbook xlWorkbook = xlApp.Workbooks.Add();

                    // First Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet1 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets[1];
                    xlWorksheet1.Name = "Opening Stock Details";

                    // Headers for first sheet
                    string[] headers1 = { "ItemCode", "ItemName", "PhysicalStock" };
                    for (int i = 0; i < headers1.Length; i++)
                    {
                        xlWorksheet1.Cells[1, i + 1] = headers1[i];
                        xlWorksheet1.Cells[1, i + 1].Font.Bold = true;
                    }

                    // Second Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet2 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                    xlWorksheet2.Name = "Item Master Details";

                    // Headers for second sheet
                    string[] headers2 = { "ItemCode", "ItemName" };
                    for (int i = 0; i < headers2.Length; i++)
                    {
                        xlWorksheet2.Cells[1, i + 1] = headers2[i];
                        xlWorksheet2.Cells[1, i + 1].Font.Bold = true;
                    }

                    // Get data from BL.OpeningStockSelectDt
                    dtExcel = BL.OpeningStockSelectDt("ItemDetails", "", "", "", "", "");

                    // Insert data into second sheet
                    if (dtExcel != null && dtExcel.Rows.Count > 0)
                    {
                        for (int row = 0; row < dtExcel.Rows.Count; row++)
                        {
                            xlWorksheet2.Cells[row + 2, 1] = dtExcel.Rows[row]["ItemCode"].ToString(); // Column 1: ItemCode
                            xlWorksheet2.Cells[row + 2, 2] = dtExcel.Rows[row]["ItemName"].ToString(); // Column 2: ItemName
                        }
                    }

                    // Save and Open Excel
                    xlWorkbook.SaveAs(filePath);
                    xlWorkbook.Close();
                    xlApp.Quit();

                    // Open the Excel file automatically
                    System.Diagnostics.Process.Start(filePath);
                }
            }
            else
            {
                MessageBox.Show("Please select the Type", SW.strCompanyName);
                return;
            }

        }

        private void cboType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                GrdStkOpen.Rows.Clear();
            }
                if (cboType.Text == "WIP")
                {

                    GrdStkOpen.Columns[4].Visible = true;
                    GrdStkOpen.Columns[5].Visible = true;

                }
                else
                {

                    GrdStkOpen.Columns[4].Visible = false;
                    GrdStkOpen.Columns[5].Visible = false;
                }
            
        }

        private void label5_Click(object sender, EventArgs e)
        {

        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            txtEntDate.Text=  Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (txtEntDate.Text != "")
            {
                SW.IsDate(txtEntDate.Text);
                string date = txtEntDate.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP6_Validated(object sender, EventArgs e)
        {

        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {

        }

        private void DTP5_Validated(object sender, EventArgs e)
        {

        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {

        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {

        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {

        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {

        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {

        }

        private void TxtSLocCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Enter_1(object sender, EventArgs e)
        {
            label8.Visible = true;
        }

        private void TxtSLocCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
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

        private void TxtSLocCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "OpeningStock");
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

        private void TxtSLocCode_Leave_1(object sender, EventArgs e)
        {
            label8.Visible = false;
        }

        private void TxtFrom_Enter_1(object sender, EventArgs e)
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

        private void TxtFrom_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtFrom_Leave_1(object sender, EventArgs e)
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

        private void DTP5_Validated_1(object sender, EventArgs e)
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

        private void DTP5_ValueChanged_1(object sender, EventArgs e)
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

        private void TxtTo_Enter_1(object sender, EventArgs e)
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

        private void TxtTo_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtTo_Leave_1(object sender, EventArgs e)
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

        private void DTP6_Validated_1(object sender, EventArgs e)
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

        private void DTP6_ValueChanged_1(object sender, EventArgs e)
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

        private void button2_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {

        }

        private void button1_Click_1(object sender, EventArgs e)
        {

            try
            {
                TxtSEntNo.Clear();
                TxtSLocCode.Clear();
                TxtSLocName.Clear();
                GrdSlNo.Rows.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                FillGrid1();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillGrid1()
        {
            //GrdType.Rows.Clear();
            con = SW.SwotConnection();
            DataTable dtf = new DataTable();
            dtf = BL.OpeningStockSelectDt("ShowAll", "", MdlAuto.StrAccYear,"", "", "");
            if (dtf.Rows.Count > 0)
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dtf;
                SW.SWRowHeaderNo(GrdType);
            }
            else
            {
                GrdType.AutoGenerateColumns = false;
                GrdType.DataSource = dtf;
                GrdType.Refresh();
            }
                //for (int i = 0; i < dtf.Rows.Count; i++)
                //{
                //    GrdType.Rows.Add();

                //    GrdType.Rows[i].Cells[0].Value = dtf.Rows[i]["EntryNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = (Convert.ToDateTime(dtf.Rows[i]["EntDt"])).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = dtf.Rows[i]["LocationCode"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dtf.Rows[i]["LocationCode"].ToString());
                    
                //}
            
        }      
        private void button2_Click_1(object sender, EventArgs e)
        {
            if (TxtSLocCode.Text != "")
            {
                FillGrid();
            }

            else
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            GrdStkOpen.Rows.Clear();
            CodeGen();
        }

        private void TxtSLocCode_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void TxtSEntNo_TextChanged(object sender, EventArgs e)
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
        }
        private void InnerDataDelLot(DataTable DT1)
        {
            try
            {
                string InvNo = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData7.Rows[j - 1]["EntryNo"].ToString() == InvNo && DtData7.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value)))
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

                    Max_Lot = Max_Lot + 1;
                    //if (Convert.ToBoolean(GrdLot.Rows[i].Cells[11].Value) == true)
                    //{
                    int SINo;
                    SINo = SW.SWGetMaxCode("Tbl_SupGrnLot", "SlNo", "", "", "", "");
                    string aa = Convert.ToString(string.Format("{0:D5}", Max_Lot));
                    string a = SW.SWDateNow().ToString("yyyy").Substring(2, 2);

                    string BarCode;
                    BarCode = Convert.ToString("OP" + TxtLocationCode.Text + "" + a + "" + aa);

                    DRow7 = DtData7.NewRow();
                    DRow7["EntryNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtEntNo.Text + '/' + TxtAccYear.Text);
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
            else
            {
                return;
            }
        }

        private void btnLotCancel_Click(object sender, EventArgs e)
        {
            GrdLot.Rows.Clear();
            PnlLot.Visible = false;
            PnlLot.SendToBack();
            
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

        private void GrdLot_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            LotQty();
        }

        private void GrdLot_Validated(object sender, EventArgs e)
        {
            LotQty();
        }

        private void GrdLot_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdLot);
        }

        private void GrdLot_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdLot);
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

        public void GenerateBarCode()
        {
            DataTable dt = new DataTable();
            byte[] imgbyte = null;
            int Max = DtAllocate7.Rows.Count;
           // string com = TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text;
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

                        dt = BL.OpeningStock(TxtLocationCode.Text, BRCode, txtEntDate.Text, TxtAccYear.Text, cboType.Text, Incno, DtAllocate, 
                            DtAllocate1, DtAllocate2, txtRemarks.Text, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                            "InsertBRCode", DtAllocate7, imgbyte, new DataTable(),"");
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
             string com = TxtLocationCode.Text + "" + TxtEntNo.Text + "/" + TxtAccYear.Text;
            //string grn = TxtLocationCode.Text + TxtGrnNo.Text + "/" + TxtAccYear.Text;
            DataTable DS = new DataTable();

            DS = BL.OpeningStockSelectDt("GetBarCode", com, "", "", "", "");
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    SW.Readinifile();
                    RptOut = new ReportDocument();
                    string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                    String reportPath = String.Format("{0}" + "Reports\\Opitemstk.rpt", PathNew);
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
                    string strFormula = "({Tbl_ItemOpenStkLot.BarCode} = '" + data.ToString() + "')";

                    //  string strFormula = "({Tbl_ItemMaster.ItemCode} = '" + txtItemcode.Text + "')";
                    //string strFormula = ("({Tbl_SupGrnLot.GrnNo} = ") + data.ToString() + ")";
                    //FrmRptView frmrep1 = new FrmRptView("Reports//Bar1.rpt", strFormula, "all", "", "", 0, "");
                    //  frmrep1.Show();
                    // int Copy = Convert.ToInt32(DS.Tables[0].Rows[i]["AcceptedQty"]);

                  //  int ncopy = Convert.ToInt32(DS.Rows[i]["LotQty"]);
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

        

        private void GrdCutBit_Leave(object sender, EventArgs e)
        {
            Double count = 0.0;
            Double a = 0.0;

            for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
            {
                count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[5].Value);
                a = a + count;
            }
            TxtCutBitTotalQty.Text = a.ToString();
        }
        private void CutBitDataDel(DataTable DT2)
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
                        string MachineCode = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);
                        if ((DtData72.Rows[j - 1]["EntryNo"].ToString() == VntSchNo & (DtData72.Rows[j - 1]["ItemCode"].ToString() == MachineCode)))
                        {
                            DtData72.Rows.Remove(DtData72.Rows[j - 1]);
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
        public void DataTable_CutBit()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntNo.Text + "/" + TxtAccYear.Text;
                CutBitDataDel(DtData72);
                int j = 0;
                for (int i = 0; i < GrdCutBit.RowCount - 1; i++)
                {
                    if (Convert.ToDouble(GrdCutBit.Rows[i].Cells[4].Value) > 0)
                    {
                        DRow72 = DtData72.NewRow();
                        DRow72["EntryNo"] = Convert.ToString(com);
                        DRow72["ItemCode"] = Convert.ToString(GrdStkOpen.CurrentRow.Cells[2].Value);
                        DRow72["CutBitItemCode"] = Convert.ToString(TxtCutBitItemCode.Text);
                        DRow72["Length"] = Convert.ToString(GrdCutBit.Rows[i].Cells[2].Value);
                        DRow72["Width"] = Convert.ToString(GrdCutBit.Rows[i].Cells[3].Value);
                        //DRow72["StockQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[4].Value);
                        DRow72["ReqQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[4].Value);
                        DRow72["StockQty"] = Convert.ToString(GrdCutBit.Rows[i].Cells[5].Value);
                        DRow72["SlNo"] = Convert.ToInt16(j + 1);
                        DRow72["RowNo"] = Convert.ToInt16(GrdStkOpen.CurrentCell.RowIndex + 1);
                        DtData72.Rows.Add(DRow72);
                        DtAllocate72 = DtData72;
                        j = j + 1;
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
        private void BtnCutBitOK_Click(object sender, EventArgs e)
        {
            try
            {
                Double ReqQty = Convert.ToDouble(TxtCutBitReqQty.Text);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdCutBit.Rows.Count - 1; i++)
                {
                    count = Convert.ToDouble(GrdCutBit.Rows[i].Cells[4].Value);
                    a = a + count;
                }
                TxtCutBitTotalQty.Text = a.ToString();
                if (ReqQty == a)
                {
                    DataTable_CutBit();
                    GrpCutBit.SendToBack();
                    GrpMain.Visible = true;
                    PnlSlNo.Visible = true;
                    GrpCutBit.Visible = false;
                }
                else
                {
                    MessageBox.Show("Request and Toatl Quantity Mismatch::" + a, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdCutBit.CurrentRow.Cells[4].Selected = true;
                }
            Skip:
                return;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnCutBitCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdCutBit.Rows.Clear();
                GrpCutBit.SendToBack();
                GrpMain.Visible = true;
                PnlSlNo.Visible = true;
                GrpCutBit.Visible = false;
                SW.SWRowHeaderNo(GrdCutBit);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtfileupload_TextChanged(object sender, EventArgs e)
        {

        }

        private void label10_Click(object sender, EventArgs e)
        {

        }
    }
}
