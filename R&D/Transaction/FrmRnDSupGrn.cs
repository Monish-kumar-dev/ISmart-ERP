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
    public partial class FrmRnDSupGrn : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;

        DataTable dt = new DataTable();

        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();


        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();

        DataRow DRow1 = null;
        DataRow DRow2 = null;
        DataRow DRow3 = null;
        DataRow DRow4 = null;
        DataRow DRow5 = null;

        public FrmRnDSupGrn()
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
                    IncNo = SW.SWGetMaxCode("Tbl_RnDSupGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtGrnNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
                    TxtGrnDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtGrnDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                    TxtSupCode.Focus();
                }
            }
        }


        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    IncNo = SW.SWGetMaxCode("Tbl_RnDSupGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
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
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();

            for (int i = 0; i < GrdSupGrn.RowCount - 1; i++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                DRow1["ItemCode"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[0].Value);
                DRow1["PndQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value);
                DRow1["ReceivedQty"] = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                DRow1["Uom"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[4].Value);
                DRow1["PPC"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[5].Value);
                DRow1["NOC"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[6].Value);
                DRow1["Remarks"] = Convert.ToString(GrdSupGrn.Rows[i].Cells[7].Value);
                DRow1["SlNo"] = Convert.ToInt32(i + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }

            DtAllocate1 = DtData1;
            DtAllocate2 = DtData2;
            DtAllocate3 = DtData3;
            DtAllocate4 = DtData4;
            DtAllocate5 = DtData5;

            DtInsert = BL.RnDSupGrn(Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text), TxtGrnDate.Text, TxtGrnNo.Text, TxtAccYear.Text, TxtSupCode.Text, TxtSupName.Text,
            TxtDcNo.Text, TxtDcDate.Text, TxtBillNo.Text, TxtBillDate.Text, SWOT_MFG.MdlAuto.StrUserName,
            (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TxtLocationCode.Text, TxtLocationName.Text, CmbPoType.Text, DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("Grn No" + " " + Convert.ToString(TxtGrnNo.Text) + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DataTableClear();
                GrdSupGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                DtData1.Rows.Clear();
                SW.SetFunctionalrights("R & D", "Supplier GRN");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                TxtLocationCode.Focus();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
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
                        SW.SWComSearch("select distinct GrnNo,SupplierCode,SupplierName from Tbl_RnDSupGrnHd where Accyear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", "GoodsReceiptNote(Supplier)", "GrnNo", "SupplierCode", this, "where", "Goods Receipt No", "Supplier Code", "Asc", "SupplierName", "Supplier Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "BatchLocation":
                        SW.SWComSearch("select distinct MfgPreFix,MfgCode,MfgName from Tbl_MFGLocation where MfgType='Vendor' and MfgCode='" + TxtSupCode.Text + "' ", "BatchLocation", "MfgPreFix", "MfgCode", this, "where", "MFG Location", "Vendor Code", "ASC", "MfgName", "Vendor Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Supplier":

                        if (CmbPoType.Text == "With PO")
                        {
                            SW.SWComSearch("select distinct a.SupCode,b.PartyName from ViwPoGrnPnd a, Tbl_VendorHd b  where a.SupCode=b.PartyCode and  a.LocationCode='" + TxtLocationCode.Text + "' ", "Supplier", "a.SupCode", "b.PartyName", this, "where", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct PartyCode,PartyName from Tbl_VendorHd ", "Supplier", "PartyCode", "PartyName", this, "", "Supplier Code", "Supplier Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "PO":
                        SW.SWComSearch("select a.PoNo,a.PoDate,a.ItemCode,b.ItemName,a.PndQty,b.Uom  from ViwPoGrnPnd  a,ViwItem b where  a.ItemCode=b.ItemCode and  a.LocationCode='" + TxtLocationCode.Text + "' and  a.SupCode=  '" + Convert.ToString(TxtSupCode.Text) + "' ", "PO", "a.PoNo", "a.PoDate", this, "where", "Order No", "Order Date", "Desc", "a.ItemCode", "Item Code", "b.ItemName", "Item Name", "a.PndQty", "Pending Qty", "b.uom", "Uom", "", "", "", 0, "");
                        break;

                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode , B.LocationName,B.StateName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '"+MdlAuto.StrUserName+"'";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "ASC", "B.StateName", "State Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        if (CmbPoType.Text == "With PO")
                        {
                            //SW.SWComSearch("select distinct a.ItemCode,a.ItemName,b.PndQty,a.Uom from Tbl_ItemHd a,ViwPoGrnPnd b where a.ItemCode=b.ItemCode  and b.SupCode='"+ TxtSupCode.Text+"' and b.LocationCode='"+ TxtLocationCode.Text+"' ", "Item1", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "b.PndQty", "Pending Qty", "a.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                            string sql = "select * from (select a.ItemCode,a.ItemName,sum(b.PndQty) as PndQty ,a.Uom from Tbl_ItemHd a,ViwPoGrnPnd b where a.ItemCode=b.ItemCode  and b.PndQty>0  and b.SupCode='" + TxtSupCode.Text + "' and b.LocationCode='" + TxtLocationCode.Text + "' group by a.ItemCode,a.ItemName,a.Uom) as a";
                            SW.SWComSearch(sql, "Item1", "a.ItemCode", "a.ItemName", this, "", "Item Code", "Item Name", "Asc", "a.PndQty", "Pending Qty", "a.Uom", "Uom", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct ItemCode,ItemName,Uom from Tbl_ItemHd where Approval=1", "Item", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "Uom", "Uom", "", "", "", "", "", "", "", "", "", 0, "");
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

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "GoodsReceiptNote(Supplier)":
                        TxtSGrnNo.Text = FrmView.listvar;
                        break;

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
                        CodeGen();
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
                                RowCount = GrdSupGrn.RowCount;
                                GrdSupGrn.Rows.Add();
                                GrdSupGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                                GrdSupGrn.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.Rows[RowCount - 1].Cells[3];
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
                                GrdSupGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdSupGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                                GrdSupGrn.CurrentRow.Cells[3].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.CurrentRow.Cells[3];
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
                                GrdSupGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdSupGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                GrdSupGrn.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.Rows[RowCount - 1].Cells[3];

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
                                GrdSupGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdSupGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdSupGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                GrdSupGrn.CurrentRow.Cells[3].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.CurrentRow.Cells[3];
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
                            if (SW.SWGridCheckReaptedTwo(GrdSupGrn, FrmView.listvar, FrmView.ListSubVar1, 2, 8))
                            {
                                RowCount = GrdSupGrn.RowCount;
                                GrdSupGrn.Rows.Add();

                                GrdSupGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                                GrdSupGrn.Rows[RowCount - 1].Cells[3].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdSupGrn.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar1;
                                GrdSupGrn.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar2;
                                GrdSupGrn.Rows[RowCount - 1].Cells[10].Value = SW.SWGetTblFld("OrdQty", "Tbl_POSupplierDt", "PoNo", FrmView.listvar, "ItemCode", FrmView.ListSubVar1, "", "");

                                GrdSupGrn.Rows[RowCount - 1].Cells[11].Value = FrmView.ListSubVar3;
                                GrdSupGrn.Rows[RowCount - 1].Cells[17].Value = FrmView.ListSubVar4;
                                GrdSupGrn.Rows[RowCount - 1].Cells[13].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.Rows[RowCount - 1].Cells[13];

                            }
                            else
                            {
                                MessageBox.Show("This Order No  and Item Code Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdSupGrn, FrmView.listvar, 8))
                            {
                                GrdSupGrn.CurrentRow.Cells[2].Value = FrmView.listvar;
                                GrdSupGrn.CurrentRow.Cells[3].Value = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                                GrdSupGrn.CurrentRow.Cells[8].Value = FrmView.ListSubVar1;
                                GrdSupGrn.CurrentRow.Cells[9].Value = FrmView.ListSubVar2;
                                GrdSupGrn.CurrentRow.Cells[11].Value = FrmView.ListSubVar3;
                                GrdSupGrn.CurrentRow.Cells[17].Value = FrmView.ListSubVar4;

                                GrdSupGrn.CurrentRow.Cells[13].Selected = true;
                                GrdSupGrn.CurrentCell = GrdSupGrn.CurrentRow.Cells[13];
                            }
                            else
                            {
                                MessageBox.Show("This Order No  and Item Code Already Exists", SW.strCompanyName);
                            }
                        }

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
                DataSet DS = new DataSet();
                DS = BL.RnDSupGrnSelect("SelectHd", GoodsReceiptNo, "", "", "");
                if (DS.Tables[0].Rows.Count > 0)
                {



                    string[] no = GoodsReceiptNo.Split('/');

                    TxtGrnNo.Text = no[0].Substring(no[0].Length - 5, 5);

                    if (Convert.ToString(DS.Tables[0].Rows[0]["GrnDate"]) == "")
                    {
                        TxtGrnDate.Text = "";
                    }
                    else
                    {
                        TxtGrnDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["GrnDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    TxtSupCode.Text = DS.Tables[0].Rows[0]["SupplierCode"].ToString();
                    TxtSupName.Text = DS.Tables[0].Rows[0]["SupplierName"].ToString();



                    TxtDcNo.Text = DS.Tables[0].Rows[0]["DCNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["DCDate"]) == "")
                    {
                        TxtDcDate.Text = "";
                    }
                    else
                    {
                        TxtDcDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["DCDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtBillNo.Text = DS.Tables[0].Rows[0]["BillNo"].ToString();
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = DS.Tables[0].Rows[0]["LocationName"].ToString();
                    CmbPoType.Text = DS.Tables[0].Rows[0]["PoType"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["BillDate"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = Convert.ToDateTime(DS.Tables[0].Rows[0]["BillDate"]).ToString("dd/MM/yyyy");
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
                DataSet DS = new DataSet();
                DS = BL.RnDSupGrnSelect("SelectDt", GoodsReceiptNo, "", "", "");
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
                        GrdSupGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GrdSupGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PPC"].ToString();
                        GrdSupGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["NOC"].ToString();
                        GrdSupGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayPacking(String Type, string GrnNo)
        {
            try
            {
                DtData5 = BL.RnDSupGrnSelect1("SelectPacking", GrnNo, "", "", "", "");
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
                DtData3 = BL.RnDSupGrnSelect1("SerialNoMain", GrnNo, "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplaySerialNo(String Type, string GrnNo)
        {
            try
            {
                DtData4 = BL.RnDSupGrnSelect1("SerialNo", GrnNo, "", "", "", "");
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
                DtData2 = BL.RnDSupGrnSelect1("SelectPO", GrnNo, "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmRnDSupGrn_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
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
                SW.SetFunctionalrights("R & D", "Supplier GRN");
                GrdSupGrn.Enabled = true;
                DTP1.Value = DateTime.Now;
                SW.SWFormButtonStatus(this, "");

                TxtGrnNo.ReadOnly = true;

                FillGrid();
                TxtLocationCode.Focus();
                GrdInnGRN.Rows.Clear();
                GrdGrnSerial.Rows.Clear();
                TxtTot.Text = "0.00";
                CmbPoType.Text = "With PO";





                DtData1.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PndQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("PPC", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NOC", typeof(string)));



                DtData2.Columns.Add(new DataColumn("GrnNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PoNo", typeof(String)));
                DtData2.Columns.Add(new DataColumn("PoDate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("SchDate", typeof(String)));
                DtData2.Columns.Add(new DataColumn("PndQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SchQty", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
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
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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
                for (int i = 0; i < GrdGrnSlMain.Rows.Count - 1; i++)
                {


                    PreFix = Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value);
                    if (Convert.ToString(GrdGrnSlMain.Rows[i].Cells[1].Value) != "")
                    {
                        if (Convert.ToInt16(PreFix.Length) != 6)
                        {
                            MessageBox.Show("Batch Prefix Should Be Must 6 Digit", SW.strCompanyName);
                            GrdGrnSlMain.Rows[i].Cells[1].Value = "";
                            return;
                        }
                    }
                    StartNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[2].Value);
                    EndNo = Convert.ToDouble(GrdGrnSlMain.Rows[i].Cells[3].Value);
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
            GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.RnDSupGrnSelect("Fill", SWOT_MFG.MdlAuto.StrAccYear, "", "", "");
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                }
            }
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
                            if ((DtData5.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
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
                            if ((DtData4.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData4.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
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

                            if ((DtData3.Rows[inti]["GrnNo"].ToString() == Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim())) && (DtData3.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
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
                            if ((DtData2.Rows[inti]["GrnNo"].ToString() == TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
                            {
                                GridSchedule.Rows.Add();
                                GridSchedule.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["PoNo"].ToString();
                                GridSchedule.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab2.Rows[inti]["PoDate"]).ToString("dd/MM/yyyy");
                                GridSchedule.Rows[intr].Cells[3].Value = Convert.ToDateTime(DataTab2.Rows[inti]["SchDate"]).ToString("dd/MM/yyyy");
                                GridSchedule.Rows[intr].Cells[5].Value = DataTab2.Rows[inti]["SchQty"].ToString();
                                GridSchedule.Rows[intr].Cells[6].Value = DataTab2.Rows[inti]["ReceivedQty"].ToString();

                                if (DataTab2.Rows[inti]["PoSelect"].ToString() == "1")
                                {
                                    GridSchedule.Rows[intr].Cells[7].Value = true;
                                }
                                else
                                {
                                    GridSchedule.Rows[intr].Cells[7].Value = false;

                                }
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


        private void FrmRnDSupGrn_KeyPress(object sender, KeyPressEventArgs e)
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



        private void DisplayPoDetails(string SupplierCode, String ItemCode)
        {

            GridSchedule.Rows.Clear();
            string Dt = "31/03" + "/" + SWOT_MFG.MdlAuto.StrAccYear.Substring(5, 4);
            DataSet DS = new DataSet();
            DS = BL.RnDSupGrnSelect("PendingPo", Dt, TxtLocationCode.Text, SupplierCode, ItemCode);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GridSchedule.Rows.Clear();
                for (int i = 0; i < row; i++)
                {
                    GridSchedule.Rows.Add();
                    GridSchedule.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["PoNo"].ToString();
                    GridSchedule.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["PoDate"]).ToString("dd/MM/yyyy");
                    GridSchedule.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["ScheduleDate"]).ToString("dd/MM/yyyy");
                    GridSchedule.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PndQty"].ToString();
                    GridSchedule.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PndQty"].ToString();
                    GridSchedule.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["PndQty"].ToString();
                }
            }
        }

        private void GrdSupGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                string ItemType = "";

                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSupGrn, 0, 13);
                }
                if (GrdSupGrn.CurrentCell.ColumnIndex > 3)
                {
                    ChkPndQty();
                }
                if ((GrdSupGrn.CurrentCell.ColumnIndex == 4 && e.KeyCode == Keys.Enter))
                {
                    if (CmbPoType.Text == "With PO")
                    {
                        PanelPoVsSchedule.Visible = true;
                        PanelPoVsSchedule.BringToFront();
                        txtPoItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                        txtPoItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[1].Value);
                        txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[3].Value);
                        if (BtnSubmit.Text == "&Submit" || StrAction == "Save")
                        {
                            DisplayPoDetails(TxtSupCode.Text, txtPoItemCode.Text);
                        }
                        if (DtData2.Rows.Count > 0 && StrAction == "Update")
                        {

                            FillScheduleGrid(DtData2, "DtData2");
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
                            TxtSlItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[1].Value);
                            TxtSlQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[3].Value);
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
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdSupGrn.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
                        FrmV.ShowDialog(this);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GrdSupGrn);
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

        private void TxtSupCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSupCode_Enter(object sender, EventArgs e)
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

        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
            try
            {
                TxtDcDate.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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

                if (GrdSupGrn.CurrentCell.ColumnIndex > 3)
                {
                    ChkPndQty();
                }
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

                ChkPndQty();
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
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, TxtGrnDate);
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtBillDate_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if ((TxtGrnNo.Text != "") && (BtnSubmit.Text == "&Submit"))
                {
                    if (SW.ChkRepeatData("Tbl_RnDSupGrnHd", "GrnNo", TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text) == false)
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
            if (BtnSubmit.Text == "&Submit")
            {
                String Tmpvar = "";
                Tmpvar = SW.SWGetTblFldExa("DcNo", "Tbl_RnDSupGrnHd", "SupplierCode", TxtSupCode.Text, "AccYear", TxtAccYear.Text, "DCNo", TxtDcNo.Text, "LocationCode", TxtLocationCode.Text, "", "");
                if (Tmpvar != "")
                {
                    if (MessageBox.Show("This DC No already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                    {
                        TxtDcNo.Clear();
                        TxtDcNo.Focus();
                    }
                }
            }
        }

        private void Tmpvar1()
        {
            String Tmpvar1 = "";
            Tmpvar1 = SW.SWGetTblFldExa("Billno", "Tbl_RnDSupGrnHd", "SupplierCode", TxtSupCode.Text, "AccYear", TxtAccYear.Text, "BillNo", TxtBillNo.Text, "LocationCode", TxtLocationCode.Text, "", "");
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
            try
            {
                if (TxtDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("DC Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtDcDate.Text), "GRN Date") == false)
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void FrmRnDSupGrn_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("R & D", "Supplier GRN");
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
                    if (SW.ChkRepeatData("Tbl_RnDSupGrnHd", "GrnNo", Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text)))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    //if (SW.ChkReverseData("This GRN No", "TBL_SUPPINSPHD", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "Supplier Inspection"))
                    {
                        StrAction = "Update";
                    }
                    //else
                    //{
                    //    return;
                    //}
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSupGrn))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
                            SW.SetFunctionalrights("R & D", "Supplier GRN");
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
                            TxtSupCode.Focus();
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
                SW.SetFunctionalrights("R & D", "Supplier GRN");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdSupGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    GrdInnGRN.Rows.Clear();
                    GrdGrnSerial.Rows.Clear();
                    TxtSupCode.Focus();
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
                FillGrid();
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                GrdOperation.Rows.Clear();
                if (TxtSGrnNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.RnDSupGrnSelect("SelectHd", TxtSGrnNo.Text, "", "", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
                            GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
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

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells[2].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells[2].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("R & D", "Supplier GRN");
                        //FrmRnDSupGrn_Activated("", e);
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value);


                        string[] no = sp.Split('/');
                        TxtGrnNo.Text = no[0].Substring(no[0].Length - 5, 5);

                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value));


                        DisplaySchedule("", sp.ToString());
                        DisplaySerialNoMain("", sp.ToString());
                        DisplaySerialNo("SelectInner2", sp.ToString());

                        DisplayPacking("SelectInner", sp.ToString());


                        TbSupGrn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TxtSupCode.Focus();
                        //FillInnerGrid();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("R & D", "Supplier GRN");
                        //if (SW.ChkReverseData("This GRN No", "TBL_SUPPINSPHD", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "Supplier Inspection"))
                        {

                            StrAction = "Delete";
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.RnDSupGrnDelete("Delete", Convert.ToString(GrdOperation.CurrentRow.Cells[0].Value), "", "", "");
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
                    SW.SetFunctionalrights("R & D", "Supplier GRN");
                    GrdSupGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    TxtGrnNo.ReadOnly = true;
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

        private void FrmRnDSupGrn_Activated(object sender, EventArgs e)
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHp.Visible = false;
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void GrdSupGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSupGrn.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

                        if ((DtData2.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData2.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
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




        private void InnerDataDelMainSl(DataTable DT1, string ItemCode)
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

        private void InnerDataDelSerialNo(DataTable DT1, string ItemCode)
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

                        if ((DtData5.Rows[j - 1]["GrnNo"].ToString() == InvNo && DtData5.Rows[j - 1]["ItemCode"].ToString() == Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value)))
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


        public void ReadPoTable()
        {
            InnerDataDelSchedule(DtData2);
            for (int i = 0; i < GridSchedule.RowCount - 1; i++)
            {
                if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[7].Value) == true)
                {


                    string PoSelect = "0";
                    DRow2 = DtData2.NewRow();
                    DRow2["GrnNo"] = Convert.ToString(TxtLocationCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                    DRow2["ItemCode"] = Convert.ToString(txtPoItemCode.Text);
                    DRow2["PoNo"] = Convert.ToString(GridSchedule.Rows[i].Cells[0].Value);
                    DRow2["PoDate"] = Convert.ToString(GridSchedule.Rows[i].Cells[1].Value);
                    DRow2["SchDate"] = Convert.ToString(GridSchedule.Rows[i].Cells[3].Value);
                    DRow2["SchQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[4].Value);
                    DRow2["PndQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[5].Value);
                    DRow2["ReceivedQty"] = Convert.ToDouble(GridSchedule.Rows[i].Cells[6].Value);
                    if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[7].Value) == true)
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
            InnerDataDelSerialNo(DtData4, ItemCode);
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


        private void btnOk_Click(object sender, EventArgs e)
        {
            double toatl = 0.00;
            toatl = Convert.ToDouble(TxtTot.Text);
            if (toatl == Convert.ToDouble(TxtPQty.Text))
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
            double dblTotal = 0, TotQty = 0.00;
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


                DS = BL.SupplierGrnInnerSlNo(TxtLocationCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text, TxtLocationCode.Text, MfgLocation, BatchNo, GroupCode, StNo, EndNo, DtData4, "InnerChk");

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
                RangeCount = (Convert.ToDouble(EndingNo) - Convert.ToDouble(StartingNo)) + 1;
                RowCount = GrdGrnSerial.RowCount;

                if (RowCount == 0)
                {
                    GrdGrnSerial.Rows.Clear();
                }
                int i = 0;
                if (RangeCount > 0)
                {
                    while (i < RangeCount)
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
                _PndQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[11].Value);
                _DcQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[12].Value);
                _ReceivedQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[13].Value);
                _AcceptedQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[14].Value);
                _RejectedQty = Convert.ToDouble(_ReceivedQty - _AcceptedQty);

                if (CmbPoType.Text == "With PO")
                {

                    if (_ReceivedQty > _PndQty)
                    {
                        MessageBox.Show("Received Quantity should not be greater than Pending Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                        GrdSupGrn.Rows[i].Cells[13].Value = "";
                    }
                }
                if (_AcceptedQty > _ReceivedQty)
                {
                    MessageBox.Show("Accepted Quantity should not be greater than Received Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                    GrdSupGrn.Rows[i].Cells[14].Value = "";
                }
                GrdSupGrn.Rows[i].Cells[15].Value = Convert.ToDouble(_RejectedQty);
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

            string ItemType = "";

            if (Convert.ToDouble(txtPoQty.Text) == Convert.ToDouble(txtTotalPoQty.Text))
            {


                InnerDataDelSchedule(DtData2);
                ReadPoTable();



                PanelPoVsSchedule.Visible = false;
                PnlGrnPacking.Visible = false;

                ItemType = SW.SWGetTblFld("SerialNoApplicable", "Tbl_ItemHd", "ItemCode", Convert.ToString(txtPoItemCode.Text), "", "", "", "");

                if (ItemType == "Yes")
                {
                    PnlGrnserial.Visible = true;
                    PnlGrnserial.BringToFront();

                    TxtSlItemCode.Text = txtPoItemCode.Text;
                    TxtSlItemName.Text = txtPoItemName.Text;
                    TxtSlQty.Text = txtPoQty.Text;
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

            else
            {
                MessageBox.Show("TotalQty Not Same Received Quantity", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                GrdInnGRN.Rows.Clear();
            }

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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void TxtLocationCode_Enter_1(object sender, EventArgs e)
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

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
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

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape && e.KeyCode != Keys.Escape && e.KeyCode != Keys.Enter)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void TxtSupCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Supplier");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        private void TxtSupCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {

            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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

        }



        private void GrdGrnSlMain_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {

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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "RnDGRN");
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
                CmbPoType.Text = "With PO";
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
                POTotalQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void POTotalQty()
        {
            double dblTotal = 0, TotQty = 0.00;
            double PndQty = 0, RecQty = 0;
            for (int i = 0; i < GridSchedule.Rows.Count; i++)
            {
                if (Convert.ToBoolean(GridSchedule.Rows[i].Cells[7].Value) == true)
                {
                    PndQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[5].Value);
                    RecQty = Convert.ToDouble(GridSchedule.Rows[i].Cells[6].Value);
                    if (RecQty > PndQty)
                    {
                        MessageBox.Show("Received Qty Should Not Be Breater then Pending Qty", SW.strCompanyName);
                        GridSchedule.Rows[i].Cells[6].Value = "0.0";
                        return;
                    }

                    dblTotal = Convert.ToDouble(GridSchedule.Rows[i].Cells[6].Value);
                    TotQty = TotQty + dblTotal;
                }
            }
            txtTotalPoQty.Text = TotQty.ToString();

            if (txtTotalPoQty.Text == "")
            {
                txtTotalPoQty.Text = "0.0";
            }
        }

        private void GridSchedule_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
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
                POTotalQty();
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
                POTotalQty();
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
                POTotalQty();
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

                if (GrdSupGrn.CurrentRow.Cells[0].Value.ToString() != "" && GrdSupGrn.CurrentRow.Cells[0].Value != null)
                {
                    if ((GrdSupGrn.CurrentCell.ColumnIndex == 3 && Convert.ToDouble(GrdSupGrn.CurrentRow.Cells[3].Value) > 0))
                    {
                        if (CmbPoType.Text == "With PO")
                        {
                            PanelPoVsSchedule.Visible = true;
                            PanelPoVsSchedule.BringToFront();

                            txtPoItemCode.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[0].Value);
                            txtPoItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[1].Value);
                            txtPoQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[3].Value);


                            if (BtnSubmit.Text == "&Submit" || StrAction == "Save")
                            {
                                DisplayPoDetails(TxtSupCode.Text, txtPoItemCode.Text);
                            }

                            if (StrAction == "Update" && DtData2.Rows.Count > 0)
                            {
                                FillScheduleGrid(DtData2, "DtData2");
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
                                TxtSlItemName.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[1].Value);
                                TxtSlQty.Text = Convert.ToString(GrdSupGrn.CurrentRow.Cells[3].Value);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString(), SW.strCompanyName);
            }
        }

        private void GridSchedule_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            try
            {
                POTotalQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridSchedule_CellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            try
            {
                POTotalQty();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void ChkPndQty()
        {

            double Qty = 0.0, PPC = 0.0;
            double NOC = 0.00, PndQty = 0.0;

            for (int i = 0; i <= GrdSupGrn.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdSupGrn.Rows[i].Cells[5].Value) == "")
                {
                    GrdSupGrn.Rows[i].Cells[5].Value = "0.0";
                }
                if (Convert.ToString(GrdSupGrn.Rows[i].Cells[3].Value) == "")
                {
                    GrdSupGrn.Rows[i].Cells[3].Value = "0.0";
                }

                PndQty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[2].Value);
                Qty = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[3].Value);
                PPC = Convert.ToDouble(GrdSupGrn.Rows[i].Cells[5].Value);
                if (PPC > 0)
                {
                    NOC = Qty / PPC;
                    GrdSupGrn.Rows[i].Cells[6].Value = Math.Round(NOC, 2).ToString();
                }
                if (PndQty > 0)
                {
                    if (Qty > PndQty)
                    {
                        MessageBox.Show("Available Pending Qty -->" + PndQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        GrdSupGrn.Rows[i].Cells[3].Value = "0.0";
                    }
                }
            }
        }

        private void GrdSupGrn_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            ChkPndQty();
        }

        private void GridSchedule_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                POTotalQty();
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
    }
}