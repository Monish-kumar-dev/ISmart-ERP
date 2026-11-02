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

namespace SWOT_MFG
{
    public partial class FrmSTInwardNote : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        DataTable DtData1, DtData2, DtDataPO;
        DataTable DtData3;
        DataRow DRow4 = null;
        DataRow DRow5 = null;
        DataTable DtData5 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocatePO = new DataTable();
        DataRow DRow1, DRow3, DRowPO;
        bool Flag = true;

        public FrmSTInwardNote()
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

        private void SubTotal()
        {
            double totalPen = 0.00, totalRec = 0.00, TotalQty = 0.00;
            for (int i = 0; i < GrdDc.RowCount - 1; i++)
            {
                double TotPendQty = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
                totalPen = totalPen + TotPendQty;
                TxtPndQty.Text = totalPen.ToString();
                double TotRecQty = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
                totalRec = totalRec + TotRecQty;
                TxtRecQty.Text = totalRec.ToString();
            }
            TotalQty = totalPen - totalRec;
            TxtTotQty.Text = TotalQty.ToString();
        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectSTInwardNote(MdlAuto.StrAccYear, "Fill","");
            //GrdOperation.DataSource = DS.Tables[0];
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                 GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                 GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }
            //for (int i = 0; i < row; i++)
            //{
            //    GrdOperation.Rows.Add();
            //    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["STInwardNo"].ToString();
            //    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["STInwardDate"]).ToString("dd/MM/yyyy");
            //    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["OutwardNo"].ToString();
            //    GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
            //    GrdOperation.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
            //}
            
        }

        private void FillGrid1()
        {
           // GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectSTInwardNote(MdlAuto.StrAccYear, "ShowFill","");
            //GrdOperation.DataSource = DS.Tables[0];
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {

                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdOperation);
            }
            else
            {
                GrdOperation.AutoGenerateColumns = false;
                GrdOperation.DataSource = DS.Tables[0];
                GrdOperation.Refresh();
            }

               /* for (int i = 0; i < row; i++)
                {
                    GrdOperation.Rows.Add();
                    GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["STInwardNo"].ToString();
                    GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["STInwardDate"]).ToString("dd/MM/yyyy");
                    GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["OutwardNo"].ToString();
                    GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                }*/
            
        }

        public void ChangeRecord(String StrAction)
        {
            try
            {
                String Type = "";
                if (StrAction == "Save")
                {
                    Type = "Insert";
                    InsertTable(Type);
                }
                else if (StrAction == "Update")
                {
                    Type = "Update";
                    InsertTable(Type);
                }
                else if (StrAction == "Delete")
                {
                    Type = "Delete";
                    InsertTable(Type);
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
                _intIncNo = SW.SWGetMaxCode("Tbl_STInwardHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtSTInwardNo.Text = "STI" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtSTInwardDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtSTInwardDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtSTInwardDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_STInwardHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtSTInwardNo.Text = "STI" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
            }
        }

        private void InsertTable(String Type)
        {
            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            String com = TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add("STInwardNo", typeof(String));
            DtData.Columns.Add("StockType", typeof(String));
            DtData.Columns.Add("JobCardNo", typeof(String));
            DtData.Columns.Add("RetItemCode", typeof(String));
            DtData.Columns.Add("RetItemName", typeof(String));
            DtData.Columns.Add("PndQuantity", typeof(String));
            DtData.Columns.Add("DCQty", typeof(String));
            DtData.Columns.Add("RecQuantity", typeof(String));
            DtData.Columns.Add("Uom", typeof(String));
            DtData.Columns.Add("Remarks", typeof(String));
            DtData.Columns.Add("SINo", typeof(int));
            DtData.Columns.Add("ShortageQty", typeof(String));
            DtData.Columns.Add("CustomerPartNo", typeof(String));

            for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["STInwardNo"] = com.ToString();
                DRow["StockType"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[0].Value);
                DRow["JobCardNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[1].Value);
                DRow["RetItemCode"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[2].Value);
                DRow["RetItemName"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[3].Value);
                DRow["PndQuantity"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[4].Value);
                DRow["DCQty"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[5].Value);
                DRow["RecQuantity"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[6].Value);
                DRow["ShortageQty"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[7].Value);
                DRow["Uom"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[8].Value);
                DRow["Remarks"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[10].Value);
                DRow["CustomerPartNo"] = Convert.ToString(GrdSCGrn.Rows[i].Cells[11].Value);    
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

           DtInsert = BL.STInwardNote(Convert.ToString(TxtLocationCode.Text + "" + TxtSTInwardNo.Text + "/" + TxtAccYear.Text), TxtSTInwardDate.Text, TxtAccYear.Text, 
           _intIncNo, txtOutwardNo.Text, txtOutwardDate.Text, TxtBranchCode.Text, TxtBranchName.Text, TxtFromLoc.Text, TxtToLoc.Text, SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow(), 
           Type, DtAllocate, DtAllocate1, TxtLocationCode.Text, CmbProcessType.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData1.Rows.Clear();
                GrdDc.Rows.Clear();
                GrdSCGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Stock Transfer Inward Note");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbProcessType.Text = "ST&Process";
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                TxtLocationCode.Focus();
                CmbProcessType.Enabled = true;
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
                    case "Location":
                        SW.SWComSearch("SELECT distinct a.LocationCode,a.LocationName FROM Tbl_Location a,Tbl_STOutwardHd b where a.LocationCode=b.BranchCode", "Location", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "DC":
                        if (CmbProcessType.Text == "ST&Process")
                        {
                            SW.SWComSearch("select distinct OutwardNo,OutwardDate,BranchCode,BranchName from ViwSTNPnd a where BranchCode='" + TxtLocationCode.Text + "'", "DC", "OutwardNo", "OutwardDate", this, "where", "Outward No", "Outward Date", "Desc", "BranchCode", "Branch Code", "BranchName", "Branch Code", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct OutwardNo,OutwardDate,BranchCode,BranchName from ViwSTNPndNew a where BranchCode='" + TxtLocationCode.Text + "'", "DC", "OutwardNo", "OutwardDate", this, "where", "Outward No", "Outward Date", "Desc", "BranchCode", "Branch Code", "BranchName", "Branch Code", "", "", "", "", "", "", "", 0, "");
                           // SW.SWComSearch("select distinct OutwardNo,OutwardDate,BranchCode,BranchName from ViwSTNPndNew a where BranchCode='" + TxtLocationCode.Text + "' and Processtype = '" + CmbProcessType.Text + "'", "DC", "OutwardNo", "OutwardDate", this, "where", "Outward No", "Outward Date", "Desc", "BranchCode", "Branch Code", "BranchName", "Branch Code", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "FromLocation":
                        SW.SWComSearch("SELECT distinct a.LocationCode,a.LocationName FROM Tbl_Location a", "FromLocation", "a.LocationCode", "a.LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ToLocation":
                        SW.SWComSearch("SELECT distinct a.LocationCode,a.LocationName FROM Tbl_Location a where 1=1", "ToLocation", "a.LocationCode", "a.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "JobCardNo":
                        SW.SWComSearch("select a.JobCardNo,a.ItemCode,a.ItemName,a.IssueQuantity,a.ItemUom,a.CustomerPartNo from ViwSTNPnd a where OutwardNo='" + txtOutwardNo.Text + "'", "JobCardNo", "a.JobCardNo", "a.IssueItemCode", this, "where", "JobCardNo", "Item Code", "Desc", "a.IssueItemName", "Item Name", "a.IssueQuantity", "Pending Qty", "a.ItemUom", "Uom", "a.CustomerPartNo", "CustomerPartNo", "", "", "", 0, "");
                        break;

                    case "InwardNo":
                        if (txtItemcode.Text != "")
                        {
                            SW.SWComSearch("SELECT distinct A.STInwardNo,A.STInwardDate,A.OutwardNo,A.OutwardDate,b.RetItemName FROM Tbl_STInwardHd A ,Tbl_STInwarddt b where a.STInwardNo=b.STInwardNo and b.RetItemCode ='" + txtItemcode.Text + "'", "InwardNo", "A.STInwardNo", "A.STInwardDate", this, "where", "Inward No", "Inward Date", "Desc", "A.OutwardNo", "Outward No", "A.OutwardDate", "Outward Date", "b.RetItemName", "Ret ItemName", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                        SW.SWComSearch("SELECT distinct A.STInwardNo,A.STInwardDate,A.OutwardNo,A.OutwardDate FROM Tbl_STInwardHd A where 1=1", "InwardNo", "A.STInwardNo", "A.STInwardDate", this, "where", "Inward No", "Inward Date", "Desc", "A.OutwardNo", "Outward No", "A.OutwardDate", "Outward Date", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                    case "ItemCode":
                        if (TxtInwardNo.Text != "")
                        {
                            SW.SWComSearch("SELECT distinct b.RetItemCode,b.RetItemName,b.CustomerPartNo   FROM Tbl_STInwardHd A ,Tbl_STInwarddt b where a.STInwardNo=b.STInwardNo and a.STInwardNo ='" + TxtInwardNo.Text + "'", "ItemCode", "b.RetItemCode", "b.RetItemName", this, "where", "Ret ItemCode", "Ret ItemName", "Desc", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch(" select Distinct a.RetItemCode,a.RetItemName,a.CustomerPartNo from Tbl_STInwarddt a,Tbl_STInwardHd b where a.STInwardNo=b.STInwardNo ", "ItemCode", "a.RetItemCode", "a.RetItemName", this, "where", "Ret ItemCode", "Ret ItemName", "Desc", "a.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", "", "", "", "", 0, "");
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
                        TxtToLoc.Text = FrmView.listvar;
                        txtOutwardNo.Focus();

                        GrdSCGrn.Rows.Clear();
                        txtOutwardNo.Clear();
                        TxtBranchCode.Clear();
                        TxtFromLoc.Clear();
                        break;

                    case "DC":

                        //if (TxtBranchCode.Text != "")
                        //{

                        //    GrdSCGrn.Rows.Clear();
                        //    txtOutwardNo.Text = FrmView.listvar;
                        //    txtOutwardDate.Text = FrmView.ListSubVar;
                        //    TxtBranchCode.Text = FrmView.ListSubVar1;
                        //    TxtBranchName.Text = FrmView.ListSubVar2;
                        //    TxtFromLoc.Text = SW.SWGet_Name("LocationCode", "Tbl_STOutwardHd", "OutwardNo", FrmView.listvar);
                        //}

                        //else
                        //{

                            if (CmbProcessType.Text == "ST&Process")
                            {
                                txtOutwardNo.Text = FrmView.listvar;
                                txtOutwardDate.Text = FrmView.ListSubVar;
                                TxtBranchCode.Text = FrmView.ListSubVar1;
                                TxtBranchName.Text = FrmView.ListSubVar2;
                                TxtFromLoc.Text = SW.SWGet_Name("LocationCode", "Tbl_STOutwardHd", "OutwardNo", FrmView.listvar);

                                GrdSCGrn.Rows.Clear();
                                DataTable DTSubAssembly = new DataTable();
                                //DTSubAssembly = BL.DeleteSTInwardNote(FrmView.listvar, "SelectOutward", "");
                                DTSubAssembly = BL.DeleteSTInwardNote(FrmView.listvar, "SelectOutwardNew", "");
                                
                                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                                {
                                    GrdSCGrn.Rows.Add();
                                    //GrdSCGrn.Rows[i].Cells[0].Value = DTSubAssembly.Rows[i]["StockType"].ToString();
                                    GrdSCGrn.Rows[i].Cells[1].Value = DTSubAssembly.Rows[i]["JobCardNo"].ToString();
                                    GrdSCGrn.Rows[i].Cells[2].Value = DTSubAssembly.Rows[i]["ItemCode"].ToString();
                                    GrdSCGrn.Rows[i].Cells[3].Value = DTSubAssembly.Rows[i]["ItemName"].ToString();
                                    GrdSCGrn.Rows[i].Cells[4].Value = DTSubAssembly.Rows[i]["IssueQuantity"].ToString();
                                    GrdSCGrn.Rows[i].Cells[5].Value = DTSubAssembly.Rows[i]["IssueQuantity"].ToString();
                                    GrdSCGrn.Rows[i].Cells[6].Value = DTSubAssembly.Rows[i]["IssueQuantity"].ToString();
                                    GrdSCGrn.Rows[i].Cells[7].Value = "0.00";
                                    GrdSCGrn.Rows[i].Cells[8].Value = DTSubAssembly.Rows[i]["UOM"].ToString();
                                    GrdSCGrn.Rows[i].Cells[11].Value = DTSubAssembly.Rows[i]["CustomerPartNo"].ToString();
                                }
                            }
                            else
                            {
                                txtOutwardNo.Text = FrmView.listvar;
                                txtOutwardDate.Text = FrmView.ListSubVar;
                                TxtBranchCode.Text = FrmView.ListSubVar1;
                                TxtBranchName.Text = FrmView.ListSubVar2;
                                TxtFromLoc.Text = SW.SWGet_Name("LocationCode", "Tbl_STOutwardHd", "OutwardNo", FrmView.listvar);

                                GrdSCGrn.Rows.Clear();
                                DataTable DTSubAssembly = new DataTable();
                                DTSubAssembly = BL.DeleteSTInwardNote(FrmView.listvar, "SelectOutward", "");
                                for (int i = 0; i < DTSubAssembly.Rows.Count; i++)
                                {
                                    GrdSCGrn.Rows.Add();
                                    GrdSCGrn.Rows[i].Cells[0].Value = DTSubAssembly.Rows[i]["StockType"].ToString();
                                    GrdSCGrn.Rows[i].Cells[1].Value = DTSubAssembly.Rows[i]["JobCardNo"].ToString();
                                    GrdSCGrn.Rows[i].Cells[2].Value = DTSubAssembly.Rows[i]["ItemCode"].ToString();
                                    GrdSCGrn.Rows[i].Cells[3].Value = DTSubAssembly.Rows[i]["ItemName"].ToString();
                                    GrdSCGrn.Rows[i].Cells[4].Value = DTSubAssembly.Rows[i]["Quantity"].ToString();
                                    GrdSCGrn.Rows[i].Cells[5].Value = DTSubAssembly.Rows[i]["Quantity"].ToString();
                                    GrdSCGrn.Rows[i].Cells[6].Value = DTSubAssembly.Rows[i]["Quantity"].ToString();
                                    GrdSCGrn.Rows[i].Cells[7].Value = "0.00";
                                    GrdSCGrn.Rows[i].Cells[8].Value = DTSubAssembly.Rows[i]["UOM"].ToString();
                                    GrdSCGrn.Rows[i].Cells[11].Value = DTSubAssembly.Rows[i]["CustomerPartNo"].ToString();
                                }
                            }
                       // }
                        break;

                    case "FromLocation":
                        TxtFromLoc.Text = FrmView.listvar;
                        TxtToLoc.Focus();
                        break;

                    case "ToLocation":
                        TxtToLoc.Text = FrmView.listvar;
                        GrdSCGrn.Focus();
                        break;

                    case "JobCardNo":
                        int RowCount = GrdSCGrn.RowCount;
                        if ((GrdSCGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar, 1, 2))
                            {
                                RowCount = GrdSCGrn.RowCount;
                                GrdSCGrn.Rows.Add();
                                GrdSCGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                                GrdSCGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                                GrdSCGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                                GrdSCGrn.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                GrdSCGrn.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdSCGrn.Rows[RowCount - 1].Cells[11].Value = FrmView.ListSubVar4;
                                //GrdSCGrn.Rows[RowCount - 1].Cells[5].Selected = true;
                                //GrdSCGrn.CurrentCell = GrdSCGrn.Rows[RowCount - 1].Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedTwo(GrdSCGrn, FrmView.listvar, FrmView.ListSubVar, 1, 2))
                            {
                                //GrdSCGrn.CurrentRow.Cells[1].Value = FrmView.listvar;
                                //GrdSCGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                //GrdSCGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                //GrdSCGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar4;
                                //GrdSCGrn.CurrentRow.Cells[8].Value = FrmView.ListSubVar2;
                                //GrdSCGrn.CurrentRow.Cells[11].Value = FrmView.ListSubVar3;
                                //GrdSCGrn.CurrentRow.Cells[5].Selected = true;
                                //GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells[5];

                                GrdSCGrn.CurrentRow.Cells[1].Value = FrmView.listvar;
                                GrdSCGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                                GrdSCGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                                GrdSCGrn.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                                GrdSCGrn.CurrentRow.Cells[8].Value = FrmView.ListSubVar3;
                                GrdSCGrn.CurrentRow.Cells[11].Value = FrmView.ListSubVar4;
                                //GrdSCGrn.CurrentRow.Cells[5].Selected = true;
                                //GrdSCGrn.CurrentCell = GrdSCGrn.CurrentRow.Cells[5];
                            }
                            else
                            {
                                MessageBox.Show("This JobCardNo and Return ItemCode Already Exists", SW.strCompanyName);
                            }
                        }
                        break;

                    case "InwardNo":
                        TxtInwardNo.Text = FrmView.listvar;
                        break;
                    case "ItemCode":
                        txtItemcode.Text = FrmView.listvar;

                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String STInwardNo)
        {
            try
            {
                DataSet DS = new DataSet();
                string PO = Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value);
                DS = BL.SelectSTInwardNote(STInwardNo, "SelectHd", "");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    string[] no = PO.Split('/');
                    TxtSTInwardNo.Text = no[0].Substring(no[0].Length - 8, 8);
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["STInwardDate"]) == "")
                    {
                        TxtSTInwardDate.Text = "";
                    }
                    else
                    {
                        TxtSTInwardDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["STInwardDate"]).ToString("dd/MM/yyyy"));
                    }
                    txtOutwardNo.Text = DS.Tables[0].Rows[0]["OutwardNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["OutwardDate"]) == "")
                    {
                        txtOutwardDate.Text = "";
                    }
                    else
                    {
                        txtOutwardDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["OutwardDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtBranchCode.Text = DS.Tables[0].Rows[0]["BranchCode"].ToString();
                    TxtBranchName.Text = DS.Tables[0].Rows[0]["BranchName"].ToString();                   
                    TxtFromLoc.Text = DS.Tables[0].Rows[0]["FromLocation"].ToString();
                    TxtToLoc.Text = DS.Tables[0].Rows[0]["ToLocation"].ToString();
                    CmbProcessType.Text = DS.Tables[0].Rows[0]["ProcessType"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(String STInwardNo)
        {
            try
            {
                GrdSCGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SelectSTInwardNote(STInwardNo, "SelectDt", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdSCGrn.Rows.Add();
                        GrdSCGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["StockType"].ToString();
                        GrdSCGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["JobCardNo"].ToString();
                        GrdSCGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["RetItemCode"].ToString();
                        GrdSCGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["RetItemName"].ToString();
                        GrdSCGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["PndQuantity"].ToString();
                        GrdSCGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["DcQty"].ToString();
                        GrdSCGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["RecQuantity"].ToString();
                        GrdSCGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["ShortageQty"].ToString();
                        GrdSCGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Uom"].ToString();                       
                        GrdSCGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdSCGrn.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["CustomerPartNo"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDCTable(String STInwardNo, String Type)
        {
            try
            {
                try
                {
                    DtData1 = BL.DeleteSTInwardNote(STInwardNo, Type,"");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSTInwardNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_SCGrnHd", "SCGrnNo", TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtSTInwardNo.Text = "";
                        TxtSTInwardNo.Focus();
                    }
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

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtSTInwardDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void MainVisibleStatus(String Status)
        {
            if (Status == "Disable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = false;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = false;
                }
            }
            else if (Status == "Enable")
            {
                foreach (Control ReadOblyFl in this.Controls)
                {
                    if (ReadOblyFl is TextBox)
                        ((TextBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Label)
                        ((Label)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is ComboBox)
                        ((ComboBox)ReadOblyFl).Visible = true;
                    if (ReadOblyFl is Button)
                        ((Button)ReadOblyFl).Visible = true;
                }
            }
        }

        private void GrdSCGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (CmbProcessType.Text == "ST&Process")
                {
                    if (GrdSCGrn.CurrentCell.ColumnIndex == 1)
                    {
                        Callsearch("JobCardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                        FrmV.Show(this);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 1)
                {
                    LblHelp2.Visible = true;
                }
                if (GrdSCGrn.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;

                for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                {
                    double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value);
                    double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[6].Value);
                    double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[5].Value);

                    GrdSCGrn.Rows[i].Cells[7].Value = Convert.ToDouble(DcQty - RecQty);

                    if (DcQty > PndQty)
                    {
                        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                        GrdSCGrn.Rows[i].Cells[5].Value = 0;
                        return;
                    }
                    //if (RecQty > DcQty)
                    //{
                    //    MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //    GrdSCGrn.Rows[i].Cells[6].Value = 0;
                    //    return;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 1)
                {
                    LblHelp2.Visible = false;
                }
                if (GrdSCGrn.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                {
                    double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value);
                    double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[6].Value);
                    double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[5].Value);

                    GrdSCGrn.Rows[i].Cells[7].Value = Convert.ToDouble(DcQty - RecQty);

                    if (DcQty > PndQty)
                    {
                        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                        GrdSCGrn.Rows[i].Cells[5].Value = 0;
                        return;
                    }
                    //if (RecQty > DcQty)
                    //{
                    //    MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //    GrdSCGrn.Rows[i].Cells[6].Value = 0;
                    //    return;
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblDelRow.Visible = false;
                SubTotal();

                if (GrdDc.CurrentCell.ColumnIndex == 6 || GrdDc.CurrentCell.ColumnIndex == 7 || GrdDc.CurrentCell.ColumnIndex == 8)
                {
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkDcPndQty()
        {
            double DcQty = 0.0000, RecQty = 0.0000;
            string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells[1].Value);

            for (int i = 0; i < GrdDc.Rows.Count - 1; i++)
            {
                DcQty = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
                RecQty = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);

                if (RecQty > DcQty)
                {
                    MessageBox.Show("Received Qty Should Not Be Greater Than Pending Qty", SW.strCompanyName);
                    GrdDc.Rows[i].Cells[7].Value = "0.0";
                    return;
                }
            }
        }

        private void GrdDc_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblDelRow.Visible = false;
                SubTotal();

                if (GrdDc.CurrentCell.ColumnIndex == 6 || GrdDc.CurrentCell.ColumnIndex == 7)
                {
                    ChkDcPndQty();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdDc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;

                    if (GrdDc.CurrentCell.ColumnIndex == 7)
                    {
                        GrdDc.CurrentCell = GrdDc[7, GrdDc.CurrentRow.Index + 1];
                    }
                    else
                    {
                        SW.SWGridLastColRowGen(GrdDc, 0, 13);
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    String JobCardNo, RetItemCode, ProcessType;
                    JobCardNo = txtReturnItemName.Text;
                    RetItemCode = txtReturnItemCode.Text;
                    ProcessType = Convert.ToString(GrdDc.CurrentRow.Cells[0].Value);
                    SW.STRowDelete(GrdDc);
                }
                SW.SWRowHeaderNo(GrdDc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDcRetItemCode_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtDcQty_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnDcOk_Click(object sender, EventArgs e)
        {
            try
            {
                if (SW.SWGridValidate(GrdDc))
                {
                    if (Convert.ToString(GrdSCGrn.CurrentRow.Cells[5].Value) != String.Empty)
                    {
                        ChkDcPndQty();

                        InnerDataDel(DtData1);
                        if (TxtReceivedQty.Text == "")
                        {
                            TxtReceivedQty.Text = "0";
                        }

                        for (int i = 0; i < GrdDc.RowCount - 1; i++)
                        {
                            if (Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value) > 0)
                            {
                                String com = TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text;
                                DRow1 = DtData1.NewRow();
                                DRow1["STInwardNo"] = Convert.ToString(com);
                                DRow1["JobCardNo"] = txtJobCardNo.Text;
                                DRow1["RetItemCode"] = txtReturnItemCode.Text;
                                DRow1["OutwardNo"] = Convert.ToString(GrdDc.Rows[i].Cells[0].Value);
                                if (Convert.ToString(GrdDc.Rows[i].Cells[1].Value) != "")
                                {
                                    DRow1["OutwardDate"] = (Convert.ToString(GrdDc.Rows[i].Cells[1].Value).ToString()).Substring(0, 10);
                                }
                                else
                                {
                                    DRow1["OutwardDate"] = Convert.ToString(GrdDc.Rows[i].Cells[1].Value);
                                }
                                DRow1["IssueCode"] = Convert.ToString(GrdDc.Rows[i].Cells[2].Value);
                                DRow1["IssueName"] = Convert.ToString(GrdDc.Rows[i].Cells[3].Value);
                                DRow1["DcQuantity"] = Convert.ToDouble(GrdDc.Rows[i].Cells[4].Value);
                                DRow1["UOM"] = Convert.ToString(GrdDc.Rows[i].Cells[5].Value);
                                DRow1["PendingQty"] = Convert.ToDouble(GrdDc.Rows[i].Cells[6].Value);
                                DRow1["RecQty"] = Convert.ToDouble(GrdDc.Rows[i].Cells[7].Value);
                                DRow1["SINo"] = Convert.ToInt32(i + 1);
                                DRow1["RowNo"] = Convert.ToInt32(GrdSCGrn.CurrentCell.RowIndex);
                                DtData1.Rows.Add(DRow1);
                                DtAllocate1 = DtData1;
                            }
                        }

                        MainVisibleStatus("Enable");
                        GrpBox1.Visible = true;
                        GrpBox2.Visible = true;
                        GrpBox3.Visible = true;
                        GrpBoxDc.Visible = false;
                        GrdSCGrn.Visible = true;
                        DTP1.Visible = true;
                        LblHelp2.Visible = false;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnDcCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrpJobCard.Visible = false;
                GrpBoxDc.Visible = false;
                GrdDc.Rows.Clear();
                GrpBox1.Visible = true;
                GrpBox2.Visible = true;
                GrpBox3.Visible = true;
                GrpBox1.BringToFront();
                GrpBox2.BringToFront();
                GrpBox3.BringToFront();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillInnerGrid(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells[2].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdDc.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (((DtData1.Rows[inti]["STInwardNo"].ToString() == TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == txtReturnItemCode.Text) & (DtData1.Rows[inti]["JobCardNo"].ToString() == txtJobCardNo.Text)))
                            {
                                GrdDc.Rows.Add();
                                GrdDc.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OutwardNo"].ToString();
                                GrdDc.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab.Rows[inti]["OutwardDate"]).ToString("dd/MM/yyyy");
                                GrdDc.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueCode"].ToString();
                                GrdDc.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["IssueName"].ToString();
                                GrdDc.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["DcQuantity"].ToString();
                                GrdDc.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdDc.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["PendingQty"].ToString();
                                GrdDc.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["RecQty"].ToString();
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

        private void FillInnerGridNew(DataTable DataTab, String st)
        {
            try
            {
                if (Convert.ToString(GrdSCGrn.CurrentRow.Cells[2].Value) != String.Empty)
                {
                    String str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdDc.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (((DtData1.Rows[inti]["STInwardNo"].ToString() == TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == txtReturnItemCode.Text)))
                            {
                                GrdDc.Rows.Add();
                                GrdDc.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["OutwardNo"].ToString();
                                GrdDc.Rows[intr].Cells[1].Value = Convert.ToDateTime(DataTab.Rows[inti]["OutwardDate"]).ToString("dd/MM/yyyy");
                                GrdDc.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueCode"].ToString();
                                GrdDc.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["IssueName"].ToString();
                                GrdDc.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["DcQuantity"].ToString();
                                GrdDc.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdDc.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["PendingQty"].ToString();
                                GrdDc.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["RecQty"].ToString();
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

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                String SCGrnNo = Convert.ToString(TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String JobCardNo = txtReturnItemName.Text;
                        String RetItemCode = txtReturnItemCode.Text;
                        if ((DtData1.Rows[j - 1]["STInwardNo"].ToString() == SCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode))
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

        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String RetItemCode)
        {
            try
            {
                String VntSCGrnNo = Convert.ToString(TxtSTInwardNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["STInwardNo"].ToString() == VntSCGrnNo) && (DtData1.Rows[j - 1]["JobCardNo"].ToString() == txtJobCardNo.Text) && (DtData1.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode))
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

        private void GrdSCGrn_Validated(object sender, EventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                {
                    double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value);
                    double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[6].Value);
                    double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[5].Value);

                    GrdSCGrn.Rows[i].Cells[7].Value = Convert.ToDouble(DcQty - RecQty);

                    if (DcQty > PndQty)
                    {
                        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                        GrdSCGrn.Rows[i].Cells[5].Value = 0;
                        return;
                    }
                    //if (RecQty > DcQty)
                    //{
                    //    MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //    GrdSCGrn.Rows[i].Cells[6].Value = 0;
                    //    return;
                    //}
                }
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

        private void GrdSCGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdSCGrn, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (CmbProcessType.Text == "ST&Process")
                    {
                        if (GrdSCGrn.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                            FrmV.Show(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                else if (e.KeyCode == Keys.F2)
                {
                    if (GrdSCGrn.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String JobCardNo, RetItemCode, DcNo;
                            JobCardNo = Convert.ToString(GrdSCGrn.CurrentRow.Cells[1].Value);
                            RetItemCode = Convert.ToString(GrdSCGrn.CurrentRow.Cells[2].Value);
                            DcNo = Convert.ToString(txtOutwardNo.Text);
                            SW.STRowDeleteNew(GrdSCGrn);
                            InnerDataDelF2(DtData1, JobCardNo, RetItemCode);
                        }
                    }
                    CalculateTotal();
                }
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdSCGrn.Rows.Insert(GrdSCGrn.CurrentRow.Index, DataGrid);
                }
                for (int i = 0; i < GrdSCGrn.RowCount - 1; i++)
                {
                    double PndQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[4].Value);
                    double RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[6].Value);
                    double DcQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[5].Value);

                    GrdSCGrn.Rows[i].Cells[7].Value = Convert.ToDouble(DcQty - RecQty);

                    if (DcQty > PndQty)
                    {
                        MessageBox.Show("DC Quantity should not be greater than Pending Quantity:", SW.strCompanyName);
                        GrdSCGrn.Rows[i].Cells[5].Value = 0;
                        return;
                    }
                    //if (RecQty > DcQty)
                    //{
                    //    MessageBox.Show("Received Quantity should not be greater than DC Quantity:", SW.strCompanyName);
                    //    GrdSCGrn.Rows[i].Cells[6].Value = 0;
                    //    return;
                    //}
                }
                SW.SWRowHeaderNo(GrdSCGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdSCGrn.CurrentCell.ColumnIndex == 9)
                {
                    GrpBox1.Visible = false;
                    GrpBox2.Visible = false;
                    GrpBox3.Visible = false;
                    GrpBoxDc.Visible = true;
                    GrpBoxDc.BringToFront();
                    GrpBoxDc.Focus();

                    txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[1].Value);
                    txtReturnItemCode.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[2].Value);
                    txtReturnItemName.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[3].Value);                    
                    TxtReceivedQty.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[6].Value);

                    String RecQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells[6].Value);
                    String PndQty = Convert.ToString(GrdSCGrn.CurrentRow.Cells[4].Value);

                    if (ChkInnerData(DtData1, "DtData1", txtReturnItemCode.Text, txtJobCardNo.Text) == true)
                    {
                        FillInnerGrid(DtData1, "DtData1");
                    }
                    else
                    {
                        SqlConnection con;
                        con = SW.SwotConnection();
                        DataSet DS = new DataSet();
                        GrdDc.Rows.Clear();
                        String StrSql = "";
                        StrSql = "select a.LocationCode,a.BranchCode,a.OutwardNo,a.OutwardDate,a.JobCardNo,a.IssueItemCode,a.IssueItemName,a.IssueQuantity,a.Uom from ViwSTOutwardDetails A where a.OutwardNo='" + txtOutwardNo.Text + "' and a.JobCardNo='" + Convert.ToString(GrdSCGrn.CurrentRow.Cells[1].Value) + "' and a.BranchCode='" + TxtLocationCode.Text + "' Order By a.OutwardNo";

                        SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                        SDA.Fill(DS, "ViwSTOutwardDetails");
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            for (int i = 0; i < row; i++)
                            {
                                GrdDc.Rows.Add();
                                GrdDc.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["OutwardNo"].ToString();
                                GrdDc.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                                GrdDc.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["IssueItemCode"].ToString();
                                GrdDc.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["IssueItemName"].ToString();
                                GrdDc.Rows[i].Cells[4].Value = Convert.ToDouble(DS.Tables[0].Rows[i]["IssueQuantity"]).ToString();
                                GrdDc.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                                //GrdDc.Rows[i].Cells[6].Value = Convert.ToDouble(PndQty).ToString();
                               // GrdDc.Rows[i].Cells[7].Value = Convert.ToString(GrdSCGrn.CurrentRow.Cells[6].Value);
                                GrdDc.Rows[i].Cells[6].Value = Convert.ToDouble(DS.Tables[0].Rows[i]["IssueQuantity"]).ToString();
                                GrdDc.Rows[i].Cells[7].Value = Convert.ToDouble(DS.Tables[0].Rows[i]["IssueQuantity"]).ToString();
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

        private void GrdSCGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdSCGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDcJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtDcRetItemCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtDcQty_KeyDown(object sender, KeyEventArgs e)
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

        private void GrdDc_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDc);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private bool ChkInnerGridQty(DataTable DataTab)
        {
            string JobCardNo, RetItmeCode;
            Double RecQty = 0, DcQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdSCGrn.Rows.Count - 1; i++)
                {
                    if (Convert.ToDouble(GrdSCGrn.Rows[i].Cells[5].Value) > 0)
                    {
                        DcQty = 0;
                        JobCardNo = Convert.ToString(GrdSCGrn.Rows[i].Cells[1].Value);
                        RetItmeCode = Convert.ToString(GrdSCGrn.Rows[i].Cells[2].Value);
                        RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[5].Value);
                        StrFlag = true;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["STInwardNo"].ToString() == TxtLocationCode.Text + "" + TxtSTInwardNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetItmeCode))
                            {
                                DcQty = Convert.ToDouble(DataTab.Rows[inti]["RecQty"].ToString());
                                intr += 1;
                            }
                        }
                        if (DcQty == 0)
                        {
                            MessageBox.Show("DC Quantity Mismatch in Row No::" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                        DcQty = 0;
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

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (TxtBranchCode.Text == "")
                {
                    MessageBox.Show("Branch Code Should Not Be Empty");
                    return;
                }
                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_STInwardHd", "STInwardNo", TxtLocationCode.Text + TxtSTInwardNo.Text + '/' + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {
                    StrAction = "Update";
                }
                if (CmbProcessType.Text == "ST&Process")
                {
                    if (ChkInnerGridQty(DtData1) == false)
                    {
                        return;
                    }
                    GrdSCGrn.Tag = "OSSSOOOOSOOO";
                }
                else
                {
                    GrdSCGrn.Tag = "OOSSOOOOSOOO";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdSCGrn))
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

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value) != null)
                {
                    if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        SW.SetFunctionalrights("Stores", "Stock Transfer Inward Note");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";

                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtSTInwardNo.Text = sps[0].Substring(sps[0].Length - 8, 8);
                        TxtAccYear.Text = sps[1];
                        CmbProcessType.Enabled = false;
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value));
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value));
                        DisplayDCTable(Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value), "SelectDc");
                        TbSCGRN.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;
                        TbSCGRN.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 5)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Stock Transfer Inward Note");
                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                            return;
                        }
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.DeleteSTInwardNote(Convert.ToString(GrdOperation.CurrentRow.Cells["STInwardNo"].Value), "Delete","");
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            FillGrid();
                            CmbProcessType.Enabled = true;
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Stores", "Stock Transfer Inward Note");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData1.Rows.Clear();
                    GrdDc.Rows.Clear();
                    GrdSCGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CmbProcessType.Text = "ST&Process";
                    CodeGen();
                    TxtLocationCode.Focus();
                    CmbProcessType.Enabled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (CmbProcessType.Text == "ST&Process")
                    {
                        if (GrdSCGrn.CurrentCell.ColumnIndex == 1)
                        {
                            Callsearch("JobCardNo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                            FrmV.Show(this);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtUnit_KeyPress(object sender, KeyPressEventArgs e)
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

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtInwardNo.Clear();
                txtItemcode.Clear();
                FillGrid1();
                TxtInwardNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbSCGRN_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSCGRN.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    GrdDc.Rows.Clear();
                    GrdSCGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        GrdDc.Rows.Clear();
                        GrdSCGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);                       
                        CodeGen();
                        CmbProcessType.Enabled = true;
                        CmbProcessType.Text = "ST&Process";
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHp.Visible = true;
                }
            }
            catch (Exception ex)
            {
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
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                txtOutwardNo.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private bool ChkInnerData(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {
            bool ChkInnerData = false;

            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells[2].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdDc.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["STInwardNo"].ToString() == TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {
                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }
            return ChkInnerData;
        }

        private bool ChkInnerDataNew(DataTable DataTab, String st, string RetCode)
        {
            bool ChkInnerData = false;
            if (Convert.ToString(GrdSCGrn.CurrentRow.Cells[5].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    GrdDc.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if (((DtData1.Rows[inti]["SCGrnNo"].ToString() == TxtLocationCode.Text + TxtSTInwardNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["RetItemCode"].ToString() == RetCode)))
                        {
                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }
            return ChkInnerData;
        }

        private void CalculateTotal()
        {
            Double totrevqty;
            Double RecQty;
            totrevqty = 0;

            for (int i = 0; i < GrdSCGrn.Rows.Count - 1; i++)
            {
                if (GrdSCGrn.Rows[i].Cells[6].Value != null)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(GrdSCGrn.Rows[i].Cells[6].Value)))
                    {
                        RecQty = Convert.ToDouble(GrdSCGrn.Rows[i].Cells[6].Value);
                        totrevqty = totrevqty + Convert.ToDouble(RecQty);
                    }
                }
            }
            txtTotal.Text = Math.Round(totrevqty, 2).ToString();
        }

        private void GrdSCGrn_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdSCGrn.CurrentCell.ColumnIndex == 6)
            {
                CalculateTotal();
            }
        }

        private void GrdSCGrn_Leave(object sender, EventArgs e)
        {
            CalculateTotal();
        }

        private void FrmSTInwardNote_Activated(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.Focus();
                MdlAuto.StrUpate = "1";
                MdlAuto.StrDelete = "1";
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSTInwardNote_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Stores", "Subcontractor GRN");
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

        private void FrmSTInwardNote_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmSTInwardNote_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Stock Transfer Inward Note");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGridColor(GrdSCGrn);
                SW.SWGridColor(GrdDc);
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                SW.SWRowHeaderNo(GrdSCGrn);
                SW.SWRowHeaderNo(GrdDc);

                GrdSCGrn.Enabled = true;
                DTP1.Value = DateTime.Now;
                SW.SWFormButtonStatus(this, "");

                DtData1 = new DataTable();
                DtData1.Columns.Add("STInwardNo", typeof(String));
                DtData1.Columns.Add("JobCardNo", typeof(String));
                DtData1.Columns.Add("RetItemCode", typeof(String));
                DtData1.Columns.Add("OutwardNo", typeof(String));
                DtData1.Columns.Add("OutwardDate", typeof(String));
                DtData1.Columns.Add("IssueCode", typeof(String));
                DtData1.Columns.Add("IssueName", typeof(String));
                DtData1.Columns.Add("DcQuantity", typeof(String));
                DtData1.Columns.Add("UOM", typeof(String));
                DtData1.Columns.Add("PendingQty", typeof(String));
                DtData1.Columns.Add("RecQty", typeof(String));
                DtData1.Columns.Add("SINo", typeof(int));
                DtData1.Columns.Add("RowNo", typeof(int));

                TxtLocationCode.Focus();
                CmbProcessType.Text = "ST&Process";
                CodeGen();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtOutwardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("DC");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtOutwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("DC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void txtOutwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("DC");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtFromLoc_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtFromLoc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("FromLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtFromLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("FromLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtToLoc_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtToLoc_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToLocation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtToLoc_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtInwardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("InwardNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtInwardNo, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("InwardNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtInwardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InwardNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void TxtInwardNo_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInwardNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdOperation.Rows.Clear();
                if (TxtInwardNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectSTInwardNote(TxtInwardNo.Text, "Textchanged", txtItemcode.Text);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {

                        GrdOperation.AutoGenerateColumns = false;
                        GrdOperation.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNo(GrdOperation);

                       /* for (int i = 0; i < row; i++)
                        {
                            GrdOperation.Rows.Add();
                            GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["STInwardNo"].ToString();
                            GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["STInwardDate"]).ToString("dd/MM/yyyy");
                            GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["OutwardNo"].ToString();
                            GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                        }*/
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

        private void CmbProcessType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbProcessType.Text == "ST")
            {
                GrdSCGrn.Columns[0].Visible = true;
                GrdSCGrn.Columns[9].Visible = false;
                GrdSCGrn.Rows.Clear();
                txtOutwardNo.Clear();
                TxtBranchCode.Clear();
                TxtFromLoc.Clear();
            }
            else
            {
                GrdSCGrn.Columns[0].Visible = false;
                GrdSCGrn.Columns[9].Visible = true;
                GrdSCGrn.Rows.Clear();
                txtOutwardNo.Clear();
                TxtBranchCode.Clear();
                TxtFromLoc.Clear();
            }
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void txtItemcode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemcode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void txtItemcode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "STInwardNote");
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

        private void txtItemcode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(txtItemcode, lblEdit, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemcode_Leave(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtItemcode_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdOperation.Rows.Clear();
                if (txtItemcode.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectSTInwardNote(TxtInwardNo.Text, "Get", txtItemcode.Text);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {

                        GrdOperation.AutoGenerateColumns = false;
                        GrdOperation.DataSource = DS.Tables[0];
                        SW.SWRowHeaderNo(GrdOperation);
                        //txtItemcode.Clear();
                        /* for (int i = 0; i < row; i++)
                         {
                             GrdOperation.Rows.Add();
                             GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["STInwardNo"].ToString();
                             GrdOperation.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["STInwardDate"]).ToString("dd/MM/yyyy");
                             GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["OutwardNo"].ToString();
                             GrdOperation.Rows[i].Cells[3].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["OutwardDate"]).ToString("dd/MM/yyyy");
                         }*/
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
    }
}