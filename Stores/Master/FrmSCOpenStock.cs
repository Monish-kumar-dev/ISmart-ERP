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
    public partial class FrmSCOpenStock : Form
    {
        SWOTCommon SW = new SWOTCommon();        
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult;
        int IncNo;
        bool Flag = true;
        public FrmSCOpenStock()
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

        private void CodeGen()
        {
            if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                IncNo = SW.SWGetMaxCode("Tbl_SCOpenStock", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = "SO" + Convert.ToString(string.Format("{0:D5}", IncNo));
                TxtEntryDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }
        private void CodeGenNew()
        {
            if (!string.IsNullOrEmpty(TxtLocationCode.Text))
            {
                IncNo = SW.SWGetMaxCode("Tbl_SCOpenStock", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtEntryNo.Text = "SO" + Convert.ToString(string.Format("{0:D5}", IncNo));
             
            }
        }

        private void InsertData()
        {

            if (StrAction == "Save")
            {
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("SCCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("JobcardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("IssueType", typeof(String)));
            DtData.Columns.Add(new DataColumn("IssueItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("IssueItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("IssueQty", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("Norms", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReturnItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ReturnItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("NCPB", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("IncNo1", typeof(int)));
            DtData.Columns.Add(new DataColumn("Maingroup", typeof(String)));
            DtData.Columns.Add(new DataColumn("BomRev", typeof(int)));
            DtData.Columns.Add(new DataColumn("FlowRev", typeof(int)));


            string chktray = ChkTrayOpen.Checked == true ? "1" : "0";
            
            for (int i = 0; i < GridGrn.RowCount - 1; i++)
            {
                String maingroup;
                DRow = DtData.NewRow();
                DRow["SCCode"] = Convert.ToString(GridGrn.Rows[i].Cells[0].Value);
                DRow["JobcardNo"] = Convert.ToString(GridGrn.Rows[i].Cells[2].Value);
                DRow["ItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[3].Value);
                DRow["IssueType"] = Convert.ToString(GridGrn.Rows[i].Cells[5].Value);
                DRow["IssueItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[6].Value);
                DRow["IssueItemName"] = Convert.ToString(GridGrn.Rows[i].Cells[7].Value);
                DRow["IssueQty"] = Convert.ToString(GridGrn.Rows[i].Cells[8].Value);
                DRow["UOM"] = Convert.ToString(GridGrn.Rows[i].Cells[9].Value);
                DRow["Norms"] = Convert.ToString(GridGrn.Rows[i].Cells[10].Value);
                DRow["ReturnItemCode"] = Convert.ToString(GridGrn.Rows[i].Cells[11].Value);
                DRow["ReturnItemName"] = Convert.ToString(GridGrn.Rows[i].Cells[12].Value);
                DRow["Remarks"] = Convert.ToString(GridGrn.Rows[i].Cells[13].Value);
                DRow["NCPB"] = Convert.ToString(GridGrn.Rows[i].Cells[14].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                maingroup = Convert.ToString(GridGrn.Rows[i].Cells[3].Value);
                // Extract first 2 characters of Maingroup safely
                maingroup = (!string.IsNullOrEmpty(maingroup) && maingroup.Length >= 2) ? maingroup.Substring(0, 2) : "";
                DRow["Maingroup"] = maingroup;
                DRow["IncNo1"] = Convert.ToInt32(GridGrn.Rows[i].Cells[15].Value);
                DRow["BomRev"] = Convert.ToInt32(GridGrn.Rows[i].Cells[16].Value);
                DRow["FlowRev"] = Convert.ToInt32(GridGrn.Rows[i].Cells[17].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.SCOpenStkInsert(TxtLocationCode.Text, TxtLocationCode.Text + txtEntryNo.Text + '/' + txtAccYear.Text, TxtEntryDt.Text, txtAccYear.Text, IncNo.ToString(),
               TxtRemarks.Text, DtAllocate, SWOT_MFG.MdlAuto.StrUserName, chktray, txtfileupload.Text, CmbType.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                GridGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "SubContractor Wise Opening");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                GridGrn.Focus();
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "EntryNo":
                        TxtSEntryNo.Text = FrmView.listvar;
                        break;

                    case "SItem":
                        TxtSItemCode.Text = FrmView.listvar;
                        TxtSItemName.Text = FrmView.ListSubVar;
                        break;

                    case "SLocation":
                        TxtSLocCode.Text = FrmView.listvar;
                        TxtSLocName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CodeGen();
                        break;

                    case "SC":
                        int RowCount = GridGrn.RowCount;
                        if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows.Add();
                            GridGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                            GridGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                            if (ChkTrayOpen.Checked == true)
                            {
                                GridGrn.Rows[RowCount - 1].Cells[6].Selected = true;
                                GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[6];
                            }
                            else
                            {
                                GridGrn.Rows[RowCount - 1].Cells[2].Selected = true;
                                GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[2];
                            }
                        }
                        else
                        {
                            GridGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                            GridGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                            if (ChkTrayOpen.Checked == true)
                            {
                                GridGrn.CurrentRow.Cells[6].Selected = true;
                                GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[6];
                            }
                            else
                            {
                                GridGrn.CurrentRow.Cells[2].Selected = true;
                                GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[2];
                            }
                        }
                        break;
                    case "TrayItem":
                           RowCount = GridGrn.RowCount;
                        if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows.Add();
                            GridGrn.Rows[RowCount - 1].Cells[6].Value = FrmView.listvar;
                            GridGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar;
                            GridGrn.Rows[RowCount - 1].Cells[8].Value = "1";
                            GridGrn.Rows[RowCount - 1].Cells[9].Value = FrmView.ListSubVar1;
                            
                        }
                        else
                        {
                            GridGrn.CurrentRow.Cells[6].Value = FrmView.listvar;
                            GridGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar;
                            GridGrn.CurrentRow.Cells[8].Value = "1";
                            GridGrn.CurrentRow.Cells[9].Value = FrmView.ListSubVar1;
                             
                        }
                        break;
                    case "Item":
                        RowCount = GridGrn.RowCount;
                        if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows.Add();
                            GridGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.listvar;
                            GridGrn.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar;
                            GridGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar1;
                            GridGrn.Rows[RowCount - 1].Cells[5].Selected = true;
                            GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[5];
                        }
                        else
                        {
                            GridGrn.CurrentRow.Cells[2].Value = FrmView.listvar;
                            GridGrn.CurrentRow.Cells[3].Value = FrmView.ListSubVar;
                            GridGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar1;
                            GridGrn.CurrentRow.Cells[5].Selected = true;
                            GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[5];
                        }
                        break;

                    case "IssueItem":
                        string GridItemCode = Convert.ToString(GridGrn.CurrentRow.Cells[3].Value);
                        string UOM = SW.SWGet_Name("Uom", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                        if (UOM == "")
                        {
                            UOM = "NOS";
                        }
                        string GridIssueType = Convert.ToString(GridGrn.CurrentRow.Cells[5].Value);                        

                        if (GridIssueType == "Semi Finished")
                        {
                            RowCount = GridGrn.RowCount;
                            if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                RowCount = GridGrn.RowCount;
                                GridGrn.Rows.Add();
                                GridGrn.Rows[RowCount - 1].Cells[6].Value = FrmView.listvar;
                                GridGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar;                                
                                GridGrn.Rows[RowCount - 1].Cells[9].Value = UOM;
                                GridGrn.Rows[RowCount - 1].Cells[10].Value = "1.00";
                                GridGrn.Rows[RowCount - 1].Cells[8].Selected = true;
                                GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[8];
                                GridGrn.Rows[RowCount - 1].Cells[14].Value = "1.00";

                            }
                            else
                            {
                                GridGrn.CurrentRow.Cells[6].Value = FrmView.listvar;
                                GridGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar;
                                GridGrn.CurrentRow.Cells[9].Value = UOM;
                                GridGrn.CurrentRow.Cells[10].Value = "1.00";
                                GridGrn.CurrentRow.Cells[8].Selected = true;
                                GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[8];
                                GridGrn.CurrentRow.Cells[14].Value = "1.00";
                            }
                        }
                        else
                        {
                            RowCount = GridGrn.RowCount;
                            if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                RowCount = GridGrn.RowCount;
                                GridGrn.Rows.Add();
                                GridGrn.Rows[RowCount - 1].Cells[6].Value = FrmView.listvar;
                                GridGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar;
                                GridGrn.Rows[RowCount - 1].Cells[9].Value = UOM;
                                double Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomDt", "PartCode", GridItemCode, "MaterialCode", FrmView.listvar, "", ""));
                                GridGrn.Rows[RowCount - 1].Cells[10].Value = Norms;
                                GridGrn.Rows[RowCount - 1].Cells[8].Selected = true;
                                GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[8];
                                double NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BomDt", "PartCode", GridItemCode, "MaterialCode", FrmView.listvar, "", ""));
                                GridGrn.Rows[RowCount - 1].Cells[14].Value = NCPB;
                            }
                            else
                            {
                                GridGrn.CurrentRow.Cells[6].Value = FrmView.listvar;
                                GridGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar;
                                GridGrn.CurrentRow.Cells[9].Value = UOM;
                                double Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomDt", "PartCode", GridItemCode, "MaterialCode", FrmView.listvar, "", ""));
                                GridGrn.CurrentRow.Cells[10].Value = Norms;
                                GridGrn.CurrentRow.Cells[8].Selected = true;
                                GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[8];
                                double NCPB = Convert.ToDouble(SW.SWGetTblFld("NCPB", "Tbl_BomDt", "PartCode", GridItemCode, "MaterialCode", FrmView.listvar, "", ""));
                                GridGrn.CurrentRow.Cells[14].Value = NCPB;
                            }
                        }
                        break;

                    case "ReturnItem":
                        RowCount = GridGrn.RowCount;
                        if ((GridGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            RowCount = GridGrn.RowCount;
                            GridGrn.Rows.Add();
                            GridGrn.Rows[RowCount - 1].Cells[11].Value = FrmView.listvar;
                            GridGrn.Rows[RowCount - 1].Cells[12].Value = FrmView.ListSubVar;
                            GridGrn.Rows[RowCount - 1].Cells[13].Selected = true;
                            GridGrn.CurrentCell = GridGrn.Rows[RowCount - 1].Cells[13];
                        }
                        else
                        {
                            GridGrn.CurrentRow.Cells[11].Value = FrmView.listvar;
                            GridGrn.CurrentRow.Cells[12].Value = FrmView.ListSubVar;
                            GridGrn.CurrentRow.Cells[13].Selected = true;
                            GridGrn.CurrentCell = GridGrn.CurrentRow.Cells[13];
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "SC":
                        SW.SWComSearch("select distinct a.PartyCode,a.PartyName from Tbl_VendorHd a,Tbl_PricePanelApproval b where a.PartyCode=b.VendorCode and b.Flag='SubContractor' and a.PartyType in('SubContractor','Both') and PartyName<>''", "SC", "a.PartyCode", "a.PartyName", this, "where", "SubContractor Code", "SubContractor Code", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        string SCCode = Convert.ToString(GridGrn.CurrentRow.Cells[0].Value);
                       
                     //   SW.SWComSearch("select distinct a.ProductCode,a.ProductName from Tbl_SubOpMap a,Tbl_PricePanelApproval b where a.SubContractCode=b.VendorCode and b.Flag='SubContractor' and SubContractCode='" + SCCode + "'", "Item", "a.ProductCode", "a.ProductName", this, "where", "Item Code", "Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("Select distinct JobCardNo,a.Itemcode,b.ItemName,b.CustomerPartNo from Tbl_JobCard a,Tbl_ItemHd b,Tbl_SubOpMap c where LocationType='Subcontractor' and a.ItemCode=b.ItemCode and a.ItemCode=c.ProductCode and a.JobCardClose=0 and SubContractCode ='" + SCCode + "'", "Item", "a.JobCardNo", "a.Itemcode", this, "where", "JobCard No", "Item Code", "Asc", "ItemName", "Item Name", "", "", "", "", "", "", "", "", "", 0, "");
                    
                        break;
                     case "TrayItem":
                         SW.SWComSearch(" select a.itemcode,a.itemname,a.uom  from Tbl_ItemHd  a,Tbl_ItemSubGroup b , tbl_itemstock c where a.SubGroup=b.SubGroupCode and b.SubGroupCode ='TR' and b.SubGroupName='TRAY' and a.ItemCode=c.ItemCode  and c.Quantity >0", "TrayItem", "a.itemCode", "a.ItemName", this, "where", "Tray Code", "Tray Name", "Asc", "a.uom", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                            break;
                    case "IssueItem":
                        string ItemCode = Convert.ToString(GridGrn.CurrentRow.Cells[3].Value);
                        string IssueType = Convert.ToString(GridGrn.CurrentRow.Cells[5].Value);
                        
                        if (IssueType == "Semi Finished")
                        {
                            SW.SWComSearch("select RetItemCode,RetItemName from Tbl_FlowProcessDt where Status='SemiFinished' and ItemCode='" + ItemCode + "' and Opno in(select OpNo-10 from Tbl_FlowProcessDt where ItemCode='" + ItemCode + "' and Location in ('SubContractor','Both'))", "IssueItem", "RetItemCode", "RetItemName", this, "where", "Issue Item Code", "Issue Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("select distinct a.MaterialCode,b.ItemName from Tbl_BOMDt a,Tbl_ItemHd b where a.MaterialCode=b.ItemCode and a.PartCode in (select ItemCode from Tbl_FlowProcessDt where OpNo='10' and (Location='SubContractor' or Location='Both')) and a.PartCode='" + ItemCode + "'", "IssueItem", "a.MaterialCode", "b.ItemName", this, "where", "Issue Item Code", "Issue Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "ReturnItem":
                        string GridItemCode = Convert.ToString(GridGrn.CurrentRow.Cells[3].Value);
                        string GridSubCode = Convert.ToString(GridGrn.CurrentRow.Cells[0].Value);
                        string GridIssueType = Convert.ToString(GridGrn.CurrentRow.Cells[5].Value);
                        string GridIssueItemCode = Convert.ToString(GridGrn.CurrentRow.Cells[6].Value);
                        double OpNo = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", GridItemCode, "RetItemCode", GridIssueItemCode, "", ""));
                        double RetOpNo = OpNo + 10;

                        if (GridIssueType == "Semi Finished")
                        {
                            SW.SWComSearch("select distinct RetItemCode,RetItemName from Tbl_FlowProcessDt where ItemCode='" + GridItemCode + "' and OpNo>='" + RetOpNo + "'", "ReturnItem", "RetItemCode", "RetItemName", this, "where", "Return Item Code", "Return Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            //SW.SWComSearch("select RetItemCode,RetItemName from Tbl_FlowProcessDt a where ItemCode='" + GridItemCode + "' and OpNo <(SELECT MIN(OpNO) FROM Tbl_FlowProcessDt where Location='Inhouse' and ItemCode='" + GridItemCode + "')", "ReturnItem", "RetItemCode", "RetItemName", this, "where", "Return Item Code", "Return Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select distinct RetItemCode,RetItemName from Tbl_FlowProcessDt a,Tbl_SubOpMap as b where a.itemCode=b.ProductCode and a.opCode=b.OperationCode and b.SubContractCode='" + GridSubCode + "' and a.ItemCode='" + GridItemCode + "'", "ReturnItem", "RetItemCode", "RetItemName", this, "where", "Return Item Code", "Return Item Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                       
                        
                        }
                        break;

                    case "Location":
                        SW.SWComSearch("select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SLocation":
                        SW.SWComSearch("select distinct A.LocationCode,B.LocationName from Tbl_SCOpenStock A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EntryNo":
                        if (!string.IsNullOrEmpty(TxtSItemCode.Text))
                        {
                            SW.SWComSearch("Select distinct A.EntryNo,A.EntryDate from Tbl_SCOpenStock A where A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.ItemCode = '" + TxtSItemCode.Text + "' and EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "EntryNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct A.EntryNo,A.EntryDate from Tbl_SCOpenStock A where A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "EntryNo", "A.EntryNo", "A.EntryDate", this, "where", "Entry No", "Entry Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;

                    case "SItem":
                        if (!string.IsNullOrEmpty(TxtSEntryNo.Text))
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName,B.CustomerPartNo from Tbl_SCOpenStock A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.EntryNo = '" + TxtSEntryNo.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            SW.SWComSearch("Select distinct A.ItemCode,B.ItemName,B.CustomerPartNo from Tbl_SCOpenStock A,Tbl_ItemHd B where A.ItemCode = B.ItemCode and A.AccYear ='" + MdlAuto.StrAccYear + "' and A.LocationCode = '" + TxtSLocCode.Text + "' and A.EntryDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SItem", "A.ItemCode", "B.ItemName", this, "where", "Item Code", "Item Name", "Asc", "B.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("SC");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
                if (GridGrn.CurrentCell.ColumnIndex == 2)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
                if (GridGrn.CurrentCell.ColumnIndex == 6)
                {
                    if (ChkTrayOpen.Checked == true) Callsearch("TrayItem");
                    if (ChkTrayOpen.Checked == false) Callsearch("IssueItem");
                   // Callsearch("IssueItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
                if (GridGrn.CurrentCell.ColumnIndex == 11)
                {
                    Callsearch("ReturnItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GridGrn, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridGrn.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("SC");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                        FrmV.Show(this);
                    }
                    if (GridGrn.CurrentCell.ColumnIndex == 2)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                        FrmV.Show(this);
                    }
                    if (GridGrn.CurrentCell.ColumnIndex == 6)
                    {
                        if (ChkTrayOpen.Checked == true) Callsearch("TrayItem");
                        if (ChkTrayOpen.Checked == false) Callsearch("IssueItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                        FrmV.Show(this);
                    }
                    if (GridGrn.CurrentCell.ColumnIndex == 11)
                    {
                        Callsearch("ReturnItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    SW.STRowDelete(GridGrn);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GridGrn.Rows.Insert(GridGrn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GridGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString(), MdlAuto.StrComputerName);
            }
        }

        private void GridGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0 || GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 6 || GridGrn.CurrentCell.ColumnIndex == 11)
                {
                    lblh2.Visible = true;
                }
                if (GridGrn.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
                if (ChkTrayOpen.Checked == false)
                {
                    for (int i = 0; i < GridGrn.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GridGrn.Rows[i].Cells[0].Value) != "")
                        {
                            if (Convert.ToDouble(GridGrn.Rows[i].Cells[8].Value) > 0)
                            {
                                String Partno = Convert.ToString(GridGrn.Rows[i].Cells[3].Value).ToString();
                                double OPQty = Convert.ToDouble(GridGrn.Rows[i].Cells[8].Value);
                                double Norms = 1;
                                Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BOMDt", "PartCode", Partno, "MaterialCode", Convert.ToString(GridGrn.Rows[i].Cells[6].Value), "", ""));
                                //double JQTY = 1;
                                ////JQTY = Convert.ToDouble(SW.SWGetTblFld("JobCardQty", "Tbl_JobCard", "ItemCode", Partno, "JobCardNo", Convert.ToString(GridGrn.Rows[i].Cells[2].Value), "", ""));

                                //JQTY = Convert.ToDouble(SW.SWGetTblFld("Quantity", "ViwSubConWiseOpening", "ItemCode", Partno, "JobCardNo", Convert.ToString(GridGrn.Rows[i].Cells[2].Value), "", ""));
                                //if (Convert.ToString(GridGrn.Rows[i].Cells[5].Value) == "Semi Finished")
                                //{
                                //    if (JQTY < OPQty)
                                //    {
                                //        MessageBox.Show(" Quantity is Greater than JobCard Quantity" + (JQTY), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                //        GridGrn.Rows[i].Cells[8].Value = "0.00";
                                //    }
                                //}
                                //else
                                //{
                                //    if (JQTY < (OPQty / Norms))
                                //    {
                                //        MessageBox.Show(" Quantity is Greater than JobCard Quantity" + (JQTY), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Hand);
                                //        GridGrn.Rows[i].Cells[8].Value = "0.00";
                                //    }
                                //}
                            }
                        }
                    }
                }
                lblRowIns.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0 || GridGrn.CurrentCell.ColumnIndex == 2 || GridGrn.CurrentCell.ColumnIndex == 6 || GridGrn.CurrentCell.ColumnIndex == 11)
                {
                    lblh2.Visible = false;
                }
                if (GridGrn.RowCount > 1)
                {
                    lblDelRow.Visible = true;
                }
                else
                {
                    lblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GridGrn);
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
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                if(ChkTrayOpen.Checked==false ) GridGrn.Tag="SSSSSSSSNSNSSOSO";
                if(ChkTrayOpen.Checked==true  ) GridGrn.Tag="SSOOOOSSNOOOOOSO";                
                if (SW.ValidateForm(this))
                {
                    //if (SW.SWGridValidate(GridGrn))
                    //{
                        if (ChkTrayOpen.Checked == false)
                        {
                            if (Qtycheck() == false)
                            {
                                return;
                            }
                        }
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            InsertData();
                        }
                   // }
                }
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
                    SW.SetFunctionalrights("Stores", "SubContractor Wise Opening");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    GridGrn.Rows.Clear();
                    StrAction = "Save";
                    //CodeGen();
                    GridGrn.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (GridGrn.CurrentCell.ColumnIndex == 0 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("SC");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
                if (GridGrn.CurrentCell.ColumnIndex == 2 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
                if (GridGrn.CurrentCell.ColumnIndex == 6 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (ChkTrayOpen.Checked == true) Callsearch("TrayItem");
                    if (ChkTrayOpen.Checked == false) Callsearch("IssueItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
                if (GridGrn.CurrentCell.ColumnIndex == 11 && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("ReturnItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private bool Qtycheck()
        {
            bool StrFlag = true;
            for (int i = 0; i < GridGrn.RowCount - 1; i++)
            {
                if (Convert.ToString(GridGrn.Rows[i].Cells[0].Value) != "")
                {
                    if (Convert.ToDouble(GridGrn.Rows[i].Cells[8].Value) > 0)
                    {
                        String Partno = Convert.ToString(GridGrn.Rows[i].Cells[3].Value).ToString();
                        double OPQty = Convert.ToDouble(GridGrn.Rows[i].Cells[8].Value);
                        double Norms = 1;
                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BOMDt", "PartCode", Partno, "MaterialCode", Convert.ToString(GridGrn.Rows[i].Cells[6].Value), "", ""));
                        //double JQTY = 1;
                        //JQTY = Convert.ToDouble(SW.SWGetTblFld("JobCardQty", "Tbl_JobCard", "ItemCode", Partno, "JobCardNo", Convert.ToString(GridGrn.Rows[i].Cells[2].Value), "", ""));
                        //if (Convert.ToString(GridGrn.Rows[i].Cells[5].Value) == "Semi Finished")
                        //{
                        //    if (JQTY < OPQty)
                        //    {
                        //        MessageBox.Show(" Quantity is Greater than JobCard Quantity");
                        //        GridGrn.Rows[i].Cells[8].Value = "0.00";
                        //        StrFlag = false;
                        //        goto End;
                        //    }
                        //}
                        //else
                        //{
                        //    if (JQTY < (OPQty / Norms))
                        //    {
                        //        MessageBox.Show(" Quantity is Greater than JobCard Quantity");
                        //        GridGrn.Rows[i].Cells[8].Value = "0.00";
                        //        StrFlag = false;
                        //        goto End;
                        //    }
                        //}
                    }
                }
            }
        End:
            return StrFlag;

        }
        public void DisplayDtTable(String EntryNo)
        {
            try
            {
                GridGrn.Rows.Clear();
                DataSet DS = new DataSet();
                DS = BL.SCOpenStk(EntryNo, "SelectDt","","","","");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["TxtRemarks"].ToString();
                    for (int i = 0; i < row; i++)
                    {
                        GridGrn.Rows.Add();
                        GridGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["SCCode"].ToString();
                        GridGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["PartyName"].ToString();
                        GridGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["JobcardNo"].ToString();
                        GridGrn.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GridGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        GridGrn.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["IssueType"].ToString();
                        GridGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["IssueItemCode"].ToString();
                        GridGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["IssueItemName"].ToString();
                        GridGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["IssueQty"].ToString();
                        GridGrn.Rows[i].Cells[9].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                        GridGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["Norms"].ToString();
                        GridGrn.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["ReturnItemCode"].ToString();
                        GridGrn.Rows[i].Cells[12].Value = DS.Tables[0].Rows[i]["ReturnItemName"].ToString();
                        GridGrn.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GridGrn.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["NCPB"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
           // GrdViwMatRecon.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SCOpenStk(TxtSEntryNo.Text, "Fill", TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdViwMatRecon);
            }
            else
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                GrdViwMatRecon.Refresh();
            }
               /* for (int i = 0; i < row; i++)
                {
                    GrdViwMatRecon.Rows.Add();
                    GrdViwMatRecon.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["EntryNo"].ToString();
                    GrdViwMatRecon.Rows[i].Cells[1].Value = Convert.ToDateTime(DS.Tables[0].Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    GrdViwMatRecon.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SCCode"].ToString();
                    GrdViwMatRecon.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdViwMatRecon.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                    GrdViwMatRecon.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["LocationCode"].ToString();
                }*/
            
        }


        private void FillGrid1()
        {
             
            DataSet DS = new DataSet();
            DS = BL.SCOpenStk(TxtSEntryNo.Text, "ShowAll", TxtSItemCode.Text, TxtFrom.Text, TxtTo.Text, TxtSLocCode.Text);
            int row = DS.Tables[0].Rows.Count;
            if (row > 0)
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                SW.SWRowHeaderNo(GrdViwMatRecon);
                
            }
            else
            {
                GrdViwMatRecon.AutoGenerateColumns = false;
                GrdViwMatRecon.DataSource = DS.Tables[0];
                GrdViwMatRecon.Refresh();
            }
        }

        private void TpMatOpen_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TpMatOpen.SelectedTab.Text == "View")
                {
                    //GrdViwMatRecon.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    BtnSubmit.Enabled = false;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        CodeGen();
                        BtnSubmit.Enabled = true;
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

        private void TxtSEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                lblEdit.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("EntryNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSEntryNo_Leave(object sender, EventArgs e)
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

        private void TxtSEntryNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwMatRecon_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value) != null)
                {
                    if (GrdViwMatRecon.CurrentCell.ColumnIndex == 5)
                    {
                        SW.SetFunctionalrights("Stores", "SubContractor Wise Opening");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[6].Value);
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        string sp = Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value);
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        txtEntryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        txtAccYear.Text = sps[1];
                        TxtEntryDt.Text = Convert.ToDateTime(GrdViwMatRecon.CurrentRow.Cells[1].Value).ToString("dd/MM/yyyy");
                        CmbType.Text = SW.SWGet_NameTwo("Type", "Tbl_SCOpenStock", "LocationCode", TxtLocationCode.Text, "EntryNo", Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value));
                        txtfileupload.Text = SW.SWGet_NameTwo("FilePath", "Tbl_SCOpenStock", "LocationCode", TxtLocationCode.Text, "EntryNo", Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value)); 
                        DisplayDtTable(Convert.ToString(GrdViwMatRecon.CurrentRow.Cells[0].Value));
                        TpMatOpen.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TpMatOpen.Focus();
                        BtnSubmit.Enabled = false;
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

        private void GrdViwMatRecon_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwMatRecon);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdViwMatRecon_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdViwMatRecon);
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
                TxtSItemCode.Clear();
                TxtSItemName.Clear();
                TxtSEntryNo.Clear();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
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

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }  
        }

        private void TxtSLocCode_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSLocName, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSLocCode_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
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
            FillGrid();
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

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSItemName, lblEdit, 0);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    Callsearch("SItem");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (!String.IsNullOrEmpty(TxtSLocCode.Text))
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("SItem");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {
            lblEdit.Visible = false;
        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                    CodeGen();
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "SCOpenStk");
                    FrmV.Show(this);
                    e.Handled = true;
                    CodeGen();
                }
                e.Handled = true;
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
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSCOpenStock_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                e.Cancel = true;
                SW.SetFunctionalrights("Stores", "SubContractor Wise Opening");
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSCOpenStock_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWGridColor(GridGrn);
                SW.SWRowHeaderNo(GridGrn);
                SW.SWGridColor(GrdViwMatRecon);
                SW.SWRowHeaderNo(GrdViwMatRecon);
                SW.SetFunctionalrights("Stores", "SubContractor Wise Opening");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //CodeGen();
                TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                GridGrn.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmSCOpenStock_KeyPress(object sender, KeyPressEventArgs e)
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            TxtEntryDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
        }

        private void DTP1_Validated(object sender, EventArgs e)
        {
            if (TxtEntryDt.Text != "")
            {
                SW.IsDate(TxtEntryDt.Text);
                string date = TxtEntryDt.Text;
                DateTime dStDate = Convert.ToDateTime(date);
            }
        }

        private void GridGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void ChkTrayOpen_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkTrayOpen.Checked == true)
            {
                GridGrn.Columns[2].Visible = false;
                GridGrn.Columns[3].Visible = false;
                GridGrn.Columns[4].Visible = false;
                GridGrn.Columns[5].Visible = false;
                GridGrn.Columns[8].ReadOnly = true;
                GridGrn.Columns[10].Visible = false;
                GridGrn.Columns[11].Visible = false;
                GridGrn.Columns[12].Visible = false;
                GridGrn.Columns[13].Visible = false;
                GridGrn.Rows.Clear();
            }
                if (ChkTrayOpen.Checked == false )
            {
                GridGrn.Columns[2].Visible = true ;
                GridGrn.Columns[3].Visible = true;
                GridGrn.Columns[4].Visible = true;
                GridGrn.Columns[5].Visible = true;
                GridGrn.Columns[10].Visible = true;
                GridGrn.Columns[11].Visible = true;
                GridGrn.Columns[12].Visible = true;
                GridGrn.Columns[13].Visible = true;
                GridGrn.Columns[8].ReadOnly = false ;
                GridGrn.Rows.Clear();
            }
        }

        private void Btndownload_Click(object sender, EventArgs e)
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
                    xlWorksheet1.Name = "SC Opening Details";

                    // Headers for first sheet
                    string[] headers1 = { "Sc Name", "Item Code", "Item Name", "Issue ItemCode", "Issue ItemName", "Issue Qty", "Return ItemCode", "Return ItemName" };
                    for (int i = 0; i < headers1.Length; i++)
                    {
                        xlWorksheet1.Cells[1, i + 1] = headers1[i];
                        xlWorksheet1.Cells[1, i + 1].Font.Bold = true;
                    }

                    // Second Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet2 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                    xlWorksheet2.Name = "Sc Vs Operation Map";

                    // Headers for second sheet
                    string[] headers2 = { "Sc Name", "Item Code", "Item Name", "Customer PartNo" };
                    for (int i = 0; i < headers2.Length; i++)
                    {
                        xlWorksheet2.Cells[1, i + 1] = headers2[i];
                        xlWorksheet2.Cells[1, i + 1].Font.Bold = true;
                    }
                    // Get data from BL.OpeningStockSelectDt
                    dtExcel = BL.SCOpenStk1("", "Sc Vs Operation Map", "", "", "", "");

                    // Insert data into second sheet
                    if (dtExcel != null && dtExcel.Rows.Count > 0)
                    {
                        for (int row = 0; row < dtExcel.Rows.Count; row++)
                        {
                            xlWorksheet2.Cells[row + 2, 1] = dtExcel.Rows[row]["ScCode"].ToString(); // Column 1: ScCode
                            xlWorksheet2.Cells[row + 2, 2] = dtExcel.Rows[row]["ItemCode"].ToString(); // Column 2: ItemCode
                            xlWorksheet2.Cells[row + 2, 3] = dtExcel.Rows[row]["ItemName"].ToString(); // Column 3: ItemName
                            xlWorksheet2.Cells[row + 2, 4] = dtExcel.Rows[row]["CustomerPartNo"].ToString(); // Column 4: CustomerPartNo
                        }
                    }
                    // Third Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet3 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                    xlWorksheet3.Name = "Flow Process";

                    // Headers for Third sheet
                    string[] headers3 = { "Issue ItemCode", "Issue ItemName", "Customer PartNo" };
                    for (int i = 0; i < headers3.Length; i++)
                    {
                        xlWorksheet3.Cells[1, i + 1] = headers3[i];
                        xlWorksheet3.Cells[1, i + 1].Font.Bold = true;
                    }
                    // Get data from BL.OpeningStockSelectDt
                    dtExcel = BL.SCOpenStk1("", "Flow Process", "", "", "", "");

                    // Insert data into Third sheet
                    if (dtExcel != null && dtExcel.Rows.Count > 0)
                    {
                        for (int row = 0; row < dtExcel.Rows.Count; row++)
                        {
                            xlWorksheet3.Cells[row + 2, 1] = dtExcel.Rows[row]["IssueItemCode"].ToString(); // Column 1: IssueItemCode
                            xlWorksheet3.Cells[row + 2, 2] = dtExcel.Rows[row]["IssueItemName"].ToString(); // Column 2: IssueItemName
                            xlWorksheet3.Cells[row + 2, 3] = dtExcel.Rows[row]["CustomerPartNo"].ToString(); // Column 3: CustomerPartNo

                        }
                    }
                    // Forth Sheet
                    Microsoft.Office.Interop.Excel.Worksheet xlWorksheet4 = (Microsoft.Office.Interop.Excel.Worksheet)xlWorkbook.Sheets.Add(After: xlWorkbook.Sheets[xlWorkbook.Sheets.Count]);
                    xlWorksheet4.Name = "Item Master";

                    // Headers for Forth sheet
                    string[] headers4 = {"Item Code", "Item Name","Customer PartNo"};
                    for (int i = 0; i < headers4.Length; i++)
                    {
                        xlWorksheet4.Cells[1, i + 1] = headers4[i];
                        xlWorksheet4.Cells[1, i + 1].Font.Bold = true;
                    }
                    // Get data from BL.OpeningStockSelectDt
                    dtExcel = BL.SCOpenStk1("", "Item Master", "", "", "", "");

                    // Insert data into Forth sheet
                    if (dtExcel != null && dtExcel.Rows.Count > 0)
                    {
                        for (int row = 0; row < dtExcel.Rows.Count; row++)
                        {
                            xlWorksheet4.Cells[row + 2, 1] = dtExcel.Rows[row]["IssueItemCode"].ToString(); // Column 1: IssueItemCode
                            xlWorksheet4.Cells[row + 2, 2] = dtExcel.Rows[row]["IssueItemName"].ToString(); // Column 2: IssueItemName
                            xlWorksheet4.Cells[row + 2, 3] = dtExcel.Rows[row]["CustomerPartNo"].ToString(); // Column 3: CustomerPartNo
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

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
           
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Excel Files (*.xls;*.xlsx)|*.xls;*.xlsx";

            if (ofd.ShowDialog() == DialogResult.OK)
            {
                txtfileupload.Text = ofd.FileName; // Show file path in TextBox
            }
        }

        private void BtnAllItem_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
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
            //string sheetName = "SC Opening Details"; // Change if needed
            //DataTable dtExcel = LoadExcelToDataTable(filePath, sheetName);

            //if (dtExcel != null && dtExcel.Rows.Count > 0)
            //{
            //    GridGrn.Rows.Clear();

            //    String a = "Open Jobcard";
            //    int IncNo = SW.SWGetMaxCode("tbl_jobcard", "IncNo", "JobCardOpenType", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, a);
            //    // Assuming SW.SWGetMaxCode returns the last used IncNo, start from the next number
            //    IncNo = (IncNo > 0) ? IncNo : 1;
            //    foreach (DataRow row in dtExcel.Rows)
            //    {
            //        int rowIndex = GridGrn.Rows.Add(); // Add new row to DataGridView
            //        // Generate JobcardNo using IncNo
            //        string jobCardNumber = TxtLocationCode.Text + "OPJC" + IncNo.ToString("D5") + "/" + SWOT_MFG.MdlAuto.StrAccYear;
            //        GridGrn.Rows[rowIndex].Cells["GroupCode"].Value = SW.SWGet_Name("SubContractCode", "Tbl_SubOpMap", "SubContractName", row["Sc Name"].ToString());
            //        GridGrn.Rows[rowIndex].Cells["GroupName"].Value = row["Sc Name"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["JobcardNo"].Value = jobCardNumber;
            //        GridGrn.Rows[rowIndex].Cells["MatCode"].Value = row["Item Code"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["ItemName"].Value = row["Item Name"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["IssItemCode"].Value = row["Issue ItemCode"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["IssItemName"].Value = row["Issue ItemName"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["IssueQty"].Value = row["Issue Qty"].ToString();
            //        for (int i = 0; i < GridGrn.RowCount - 1; i++)
            //        {
            //            string Retitemcode, MaterialCode;
            //            Double Norms;
            //            Retitemcode = SW.SWGet_Name("RetItemCode", "tbl_flowprocessdt", "RetItemCode", row["Issue ItemCode"].ToString());
            //            MaterialCode = SW.SWGet_Name("MaterialCode", "tbl_bomdt", "PartCode", row["Item Code"].ToString());
            //            Norms = Convert.ToDouble(SW.SWGet_Name("Quantity", "tbl_bomdt", "MaterialCode", MaterialCode));
            //            if (Retitemcode == row["Issue ItemCode"].ToString())
            //            {
            //                GridGrn.Rows[i].Cells[5].Value="Semi Finished";
            //            }
            //            else 
            //            {
            //                GridGrn.Rows[i].Cells[5].Value="Material";
            //            }
            //            if (GridGrn.Rows[i].Cells[5].Value == "Semi Finished")
            //            {
            //                GridGrn.Rows[rowIndex].Cells["uom"].Value = "NOS";
            //                GridGrn.Rows[i].Cells[10].Value = "1.00";
            //            }
            //            else 
            //            {
            //                GridGrn.Rows[rowIndex].Cells["uom"].Value = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", row["Item Code"].ToString());
            //                GridGrn.Rows[i].Cells[10].Value = Norms;
            //            }
            //        }
            //        GridGrn.Rows[rowIndex].Cells["RetItemCode"].Value = row["Return ItemCode"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["RetItemName"].Value = row["Return ItemName"].ToString();
            //        GridGrn.Rows[rowIndex].Cells["IncNo1"].Value = IncNo;
            //        int BomRev = SW.SWGetMaxValue("Tbl_BOMRev", "RevNo", row["Item Code"].ToString(), "PartCode", "", "");
            //        int FlowRev = SW.SWGetMaxValue("tbl_flowprocessrev", "RevNo", row["Item Code"].ToString(), "ItemCode", "", "");
            //        GridGrn.Rows[rowIndex].Cells["BomRev"].Value = BomRev;
            //        GridGrn.Rows[rowIndex].Cells["FlowRev"].Value = FlowRev;

            //        IncNo++; // Increment IncNo for the next row
            //    }
            //}
            //else
            //{
            //    MessageBox.Show("No data found in the Excel file.");
            //}

            string sheetName = "SC Opening Details"; // Change if needed
DataTable dtExcel = LoadExcelToDataTable(filePath, sheetName);

if (dtExcel != null && dtExcel.Rows.Count > 0)
{
    GridGrn.Rows.Clear();

    string jobType = "Open Jobcard";
    int IncNo = SW.SWGetMaxCode("tbl_jobcard", "IncNo", "JobCardOpenType", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, jobType);
    IncNo = (IncNo > 0) ? IncNo : 1;

    foreach (DataRow row in dtExcel.Rows)
    {
        int rowIndex = GridGrn.Rows.Add(); // Add new row to DataGridView
        string jobCardNumber = TxtLocationCode.Text + "OPJC" + IncNo.ToString("D5") + "/" + SWOT_MFG.MdlAuto.StrAccYear;

        // Assign values from Excel to Grid
        GridGrn.Rows[rowIndex].Cells["GroupCode"].Value = SW.SWGet_Name("SubContractCode", "Tbl_SubOpMap", "SubContractName", row["Sc Name"].ToString());
        GridGrn.Rows[rowIndex].Cells["GroupName"].Value = row["Sc Name"].ToString();
        GridGrn.Rows[rowIndex].Cells["JobcardNo"].Value = jobCardNumber;
        GridGrn.Rows[rowIndex].Cells["MatCode"].Value = row["Item Code"].ToString();
        GridGrn.Rows[rowIndex].Cells["ItemName"].Value = row["Item Name"].ToString();
        GridGrn.Rows[rowIndex].Cells["IssItemCode"].Value = row["Issue ItemCode"].ToString();
        GridGrn.Rows[rowIndex].Cells["IssItemName"].Value = row["Issue ItemName"].ToString();
        GridGrn.Rows[rowIndex].Cells["IssueQty"].Value = row["Issue Qty"].ToString();

        // Determine Semi Finished or Material
        string retItemCode = SW.SWGet_Name("RetItemCode", "tbl_flowprocessdt", "RetItemCode", row["Issue ItemCode"].ToString()).ToString().Trim() ?? "";

        string issueItemCode = row["Issue ItemCode"].ToString().Trim();
        string itemCode = row["Item Code"].ToString().Trim();

        if (retItemCode.Equals(issueItemCode, StringComparison.OrdinalIgnoreCase))
        {
            GridGrn.Rows[rowIndex].Cells[5].Value = "Semi Finished";
            GridGrn.Rows[rowIndex].Cells["uom"].Value = "NOS";
            GridGrn.Rows[rowIndex].Cells[10].Value = "1.00";
        }
        else
        {
            GridGrn.Rows[rowIndex].Cells[5].Value = "Material";
            string uom = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", itemCode);
            GridGrn.Rows[rowIndex].Cells["uom"].Value = uom;

            //string materialCode = SW.SWGet_Name("MaterialCode", "tbl_bomdt", "PartCode", itemCode);
            double norms = 0;
            double.TryParse(SW.SWGet_NameTwo("Quantity", "tbl_bomdt", "PartCode", row["Item Code"].ToString(), "MaterialCode", row["Issue ItemCode"].ToString()), out norms);
            GridGrn.Rows[rowIndex].Cells[10].Value = norms;
            if (norms == 0)
            {
                double.TryParse(SW.SWGet_NameTwo("Quantity", "Tbl_BOMAlternateItem", "PartCode", row["Item Code"].ToString(), "AlterMaterialCode", row["Issue ItemCode"].ToString()), out norms);
                GridGrn.Rows[rowIndex].Cells[10].Value = norms;
            }
        }

        // Set return item details
        GridGrn.Rows[rowIndex].Cells["RetItemCode"].Value = row["Return ItemCode"].ToString();
        GridGrn.Rows[rowIndex].Cells["RetItemName"].Value = row["Return ItemName"].ToString();
        GridGrn.Rows[rowIndex].Cells["IncNo1"].Value = IncNo;

        // Get BOM and Flow revisions
        int bomRev = SW.SWGetMaxValueOpening("Tbl_BOMRev", "RevNo", itemCode, "PartCode", "", "");
        int flowRev = SW.SWGetMaxValueOpening("tbl_flowprocessrev", "RevNo", itemCode, "ItemCode", "", "");

        GridGrn.Rows[rowIndex].Cells["BomRev"].Value = bomRev;
        GridGrn.Rows[rowIndex].Cells["FlowRev"].Value = flowRev;

        IncNo++; // Increment for next row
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
    }
}