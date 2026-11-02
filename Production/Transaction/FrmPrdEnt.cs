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
using System.IO;
using ZXing;

namespace SWOT_MFG
{
    public partial class FrmPrdEnt : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();   
        //SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        
        int _intIncNo;
        int _intIncNo1;
        int Max_Lot = 0;
        String StrAction,  ErrorResult,StrSql;
        DataTable DtData = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtData8 = new DataTable();
        DataRow DRow1, DRow2, DRow4, DRow5, DRow6, DRow7, DRow8;
        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        ReportDocument RptOut = new ReportDocument();
        String ShiftName;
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

        public FrmPrdEnt()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        private void FrmPrdEnt_Load(object sender, EventArgs e)
        {
            try
            {
                CodeGen();
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);
                SW.SWGridColor(GrdJobcard);
                SW.SWGridColor(GrdPrd);
                SW.SWGridColor(GrdPart);
                SW.SWGridColor(GrdReason);
                SW.SWGridColor(GrdRej);
                SW.SWGridColor(GrdRw);
                SW.SWRowHeaderNo(GrdPrd);
                SW.SWRowHeaderNo(GrdJobcard);
                SW.SWRowHeaderNo(GrdPart);
                SW.SWRowHeaderNo(GrdReason);
                SW.SWRowHeaderNo(GrdRej);
                SW.SWRowHeaderNo(GrdRw);
                SW.SWRowHeaderNo(GrdBin);
                SW.SWGridColor(GrdBin);

                SW.SWGridColor(GrdFGStock);
                GrpPopup.Visible = false;

                SW.SetFunctionalrights("Production", "Production Entry");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
               /// FillGrid();
               // TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
               // TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                

                DtData1.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PartType", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RetItemName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PrdType", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperatorName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData1.Columns.Add(new DataColumn("StartTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("EndTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("IdleHours", typeof(string)));
                DtData1.Columns.Add(new DataColumn("PrdQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("AcceptQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ReworkQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("RejectQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Flag", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData1.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData1.Columns.Add(new DataColumn("BalQty", typeof(string)));
                DtData1.Columns.Add(new DataColumn("LotNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ProdHours", typeof(string)));
                DtData1.Columns.Add(new DataColumn("UPH", typeof(string)));
                DtData1.Columns.Add(new DataColumn("UPM", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ScrapCode", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Temperature", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OPNO", typeof(double)));
                DtData1.Columns.Add(new DataColumn("ExpectedCycleQty", typeof(string)));

                DtData2.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("IdleHours", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData2.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData4.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData4.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData4.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData4.Columns.Add(new DataColumn("Quantity", typeof(string)));
                DtData4.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData4.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData5.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData5.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReasonCode", typeof(string)));
                DtData5.Columns.Add(new DataColumn("ReasonName", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Quantity", typeof(string)));
                DtData5.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData5.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData5.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData6.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData6.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("ProductionQty", typeof(string)));
                DtData6.Columns.Add(new DataColumn("AcceptedQty", typeof(string)));
                DtData6.Columns.Add(new DataColumn("BarCode", typeof(string)));
                DtData6.Columns.Add(new DataColumn("Quantity", typeof(string)));
                DtData6.Columns.Add(new DataColumn("BinRejQty", typeof(string)));
                DtData6.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData6.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData7.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData7.Columns.Add(new DataColumn("ToolLife", typeof(string)));
                DtData7.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData7.Columns.Add(new DataColumn("RowNo", typeof(int)));

                DtData8.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData8.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData8.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData8.Columns.Add(new DataColumn("Norms", typeof(string)));
                DtData8.Columns.Add(new DataColumn("DisAssemblyWgt", typeof(string)));
                DtData8.Columns.Add(new DataColumn("DisAsmType", typeof(string)));
                DtData8.Columns.Add(new DataColumn("PhysicalStock", typeof(string)));
                DtData8.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData8.Columns.Add(new DataColumn("RowNo", typeof(int)));
                DtData8.Columns.Add(new DataColumn("DisAssemblyQty", typeof(string)));

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                Cmbjobcardtype.SelectedIndex = 0;
                string Batchno=SW.SWGet_Name("Batchno","Tbl_ProductionSettingScreen","Batchno","YES");
                 if (Batchno=="YES")  
                 {GrdJobcard.Columns[21].ReadOnly =true;
                 GrdJobcard.Tag = "SSSSSSSOOOOOOONOOOOOOSOOOOOOOOOOOO";
                 }
                 
                
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        protected void CodeGenNew123()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntBar", "SINO", "RetItemCode",TxtBinItemCode.Text , "", "");
                    TxtBinLotNo.Text = TxtBinLotNo.Text + "B" + Convert.ToString(string.Format("{0:D1}", _intIncNo));
                    //TxtBinLotNo.Text = Convert.ToString(string.Format("{0:D1}", _intIncNo));
                    //TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDt.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtEntryDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}

                    //CmbProdType.Enabled = true;

                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        protected void CodeGen()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo", "LocationCode",TxtLocationCode.Text, "AccYear",TxtAccYear.Text);
                   // TxtEntryno.Text ="PE"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                   TxtEntryno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                   TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                   if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDt.Text).ToString("MM/dd/yyyy")) == false)
                   {
                       TxtEntryDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                   }

                   CmbProdType.Enabled = true;
                    
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        protected void CodeGenNew()
        {
            try
            {
                if (BtnSubmit.Text == "&Submit" && TxtLocationCode.Text != "")
                {
                    if (string.IsNullOrEmpty(TxtAccYear.Text))
                    {
                        return; 
                    }
                   
                    _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear",TxtAccYear.Text);
                   // TxtEntryno.Text ="PE"+Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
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
                else if (StrAction == "Delete")
                {
                    StrFlagtype = "Delete";
                    InsertTable(StrFlagtype);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void InsertTable(String Type)
        {
            try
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

                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtData3 = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtAllocate3 = new DataTable();
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("MachineName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdPrd.RowCount ; i++)
                {
                    DRow = DtData.NewRow();
                    DRow["ProductionNo"] = Convert.ToString(com);
                    DRow["MachineCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                    DRow["MachineName"] = Convert.ToString(GrdPrd.Rows[i].Cells[1].Value);
                    DRow["Remarks"] = Convert.ToString(GrdPrd.Rows[i].Cells[3].Value);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }

                DataRow DRow3 = null;
                DtData3.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("MachineName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("RetItemCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("RetItemName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PrdQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("AcceptQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ReworkQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("RejectQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData3.Columns.Add(new DataColumn("StockQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ScrapCode", typeof(string)));

                for (int i = 0; i < GrdPart.RowCount - 1; i++)
                {
                    DRow3 = DtData3.NewRow();
                    DRow3["ProductionNo"] = Convert.ToString(com);
                    DRow3["JobCardNo"] = Convert.ToString(GrdPart.Rows[i].Cells[0].Value);
                    DRow3["PartNo"] = Convert.ToString(GrdPart.Rows[i].Cells[1].Value);
                    DRow3["PartName"] = Convert.ToString(GrdPart.Rows[i].Cells[2].Value);
                    DRow3["MachineCode"] = Convert.ToString(GrdPart.Rows[i].Cells[3].Value);
                    DRow3["MachineName"] = Convert.ToString(GrdPart.Rows[i].Cells[4].Value);
                    DRow3["RetItemCode"] = Convert.ToString(GrdPart.Rows[i].Cells[5].Value);
                    DRow3["RetItemName"] = Convert.ToString(GrdPart.Rows[i].Cells[6].Value);
                    DRow3["PrdQty"] = Convert.ToString(GrdPart.Rows[i].Cells[8].Value);
                    DRow3["AcceptQty"] = Convert.ToString(GrdPart.Rows[i].Cells[9].Value);
                    DRow3["ReworkQty"] = Convert.ToString(GrdPart.Rows[i].Cells[10].Value);
                    DRow3["RejectQty"] = Convert.ToString(GrdPart.Rows[i].Cells[11].Value);
                    DRow3["Remarks"] = Convert.ToString(GrdPart.Rows[i].Cells[12].Value);
                    DRow3["SINO"] = Convert.ToInt32(i + 1);
                    DRow3["StockQty"] = Convert.ToString(GrdPart.Rows[i].Cells[7].Value);
                    DRow3["ScrapWeight"] = Convert.ToString(GrdPart.Rows[i].Cells[13].Value);
                    DRow3["ScrapCode"] = Convert.ToString(GrdPart.Rows[i].Cells[14].Value);
                    DtData3.Rows.Add(DRow3);
                    DtAllocate3 = DtData3;
                }

                DtAllocate1 = DtData1;
                DtAllocate2 = DtData2;
                DtAllocate3 = DtData3;
                DtAllocate4 = DtData4;
                DtAllocate5 = DtData5;
                DtAllocate6 = DtData6;
                DtAllocate7 = DtData7;
                DtAllocate8 = DtData8;

                if (Cmbjobcardtype.Text == "Rework")
                {
                    if (ChkInnerStockCheck() == false)
                    {
                        MessageBox.Show("Jobcard Quantity mismatch", MdlAuto.StrComputerName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }

                string MaterialCode = SW.SWGet_Name("MaterialCode", "Tbl_FlowProcessAssem", "RETITEMCODE", Convert.ToString(GrdPart.CurrentRow.Cells[5].Value));

                if (MaterialCode == "")
                {
                    DtInsert = BL.PrdEntry(com.ToString(), TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text, TxtRemark.Text,
                    SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1,
                    DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, TxtLocationCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, DtAllocate6,
                    imgbyte1, DtAllocate7, DtAllocate8);
                }

                else
                {
                    DtInsert = BL.PrdEntry1(com.ToString(), TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text, TxtRemark.Text,
                    SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate1,
                    DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, TxtLocationCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, DtAllocate6,
                    imgbyte1, DtAllocate7, DtAllocate8);
                }
                
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Entry No : " + Convert.ToInt16(TxtEntryno.Text) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GenerateBarCode();
                    print();
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    DtData7.Rows.Clear();
                    DtData8.Rows.Clear();
                    GrdBin.Rows.Clear();
                    GrdTool.Rows.Clear();
                    GrdJobcard.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdReason.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    GrdDissAssem.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Production Entry");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    CmbProdType.Text = "FG";
                    CmbProdType.Enabled = true;
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    // FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    Cmbjobcardtype.SelectedIndex = 0;
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private bool ChkInnerStockCheck()
        {

            bool Chk = true;
            DataTable FinalJob = new DataTable();
            DataRow DRow;
            FinalJob.Columns.Add(new DataColumn("JobcardNo", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("LocationCode", typeof(string)));
            FinalJob.Columns.Add(new DataColumn("Qty", typeof(Double)));


            for (int i = 0; i < GrdPart.RowCount - 1; i++)
            {
                DRow = FinalJob.NewRow();
                DRow["JobcardNo"] = Convert.ToString(GrdPart.Rows[i].Cells[0].Value);
                DRow["LocationCode"] = TxtLocationCode.Text;
                DRow["ItemCode"] = Convert.ToString(GrdPart.Rows[i].Cells[5].Value);
                DRow["Qty"] = Convert.ToDouble(GrdPart.Rows[i].Cells[8].Value);
                FinalJob.Rows.Add(DRow);
            }

            DataTable Dt = new DataTable();
            Dt = BL.DataTableCheck("ProductionEntryCheckStock", StrAction, TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text, FinalJob);
            string TagValue = "False";
            bool exists = Dt.AsEnumerable().Where(d => d.Field<string>("Flag").Equals(TagValue)).Count() > 0;
            if (exists)
            {
                Chk = false;
                return false;
            }
            return Chk;
        }
       
        private void MainVisibleStatus(String Status,Form Frm)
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

        
        private void GrdPrd_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.CurrentRow.Cells[0].Value != null)
                {
                    if (GrdPrd.CurrentCell.ColumnIndex == 2)
                    {
                        TxtMachino.Text = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        TxtMachiname.Text = Convert.ToString(GrdPrd.CurrentRow.Cells[1].Value);
                        GrpPart.Visible = true;
                        GrpIdle.Visible = false;
                        GrdPrd.Visible = false;
                        GrdPart.Visible = false;
                        

                        if (StrAction == "Save")
                        {
                            txtSJobCardNo.Clear();
                            ChkStk.Visible = true;

                            if (CmbProdType.Text == "FG")
                            {
                                CboType.Text = "";
                                CboType.Items.Clear();
                                CboType.Items.Add("FG");
                                CboType.Items.Add("Sub Assembly");
                                //CboType.Items.Add("NPD");

                            }
                            else
                            {
                                CboType.Text = "";
                                CboType.Items.Clear();
                                CboType.Items.Add("FG");
                                
                                CboType.Items.Add("Sub Assembly");
                                //CboType.Items.Add("NPD");
                            }
                        }
                        else
                        {
                            ChkStk.Visible = false;
                            ChkStk.Checked = false;
                        }
                        
                        if (DtData1.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData1, "DtData1");

                            string b = SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value));
                            if (b == null || b == "") b = "0";
                            int a = Convert.ToInt16(b);
                            if (a == 1)
                            {
                                GrdJobcard.CurrentRow.Cells[21].ReadOnly = false;
                            }
                            else
                            {
                                GrdJobcard.CurrentRow.Cells[21].ReadOnly = true;
                            }
                        }
                        MainVisibleStatus("Disable", this);

                        groupBox1.Visible = false;
                        groupBox2.Visible = false;
                        groupBox3.Visible = false;



                        //string stattime = SW.SWGet_Name("StartTime", "shift", "ShiftName", CmbShift.Text);
                        //string EndTime = SW.SWGet_Name("EndTime", "shift", "ShiftName", CmbShift.Text);

                        //for (int i = 1; i <= 1; i++)
                        //{
                        //    GrdJobcard.Rows[0].Cells[9].Value = stattime;

                        //    GrdJobcard.Rows[0].Cells[10].Value = EndTime;
                        //}

                        //TimeCalculation1();

                      

                       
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

        private void GrdJobcard_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                string Idle = Convert.ToString(GrdJobcard.CurrentRow.Cells[11].Value);
                if (Idle != "" && Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 12)
                    {
                        TxtIdle.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[11].Value);
                        GrpIdle.Visible = true;
                        GrpPart.Visible = false;
                        GrdPart.Visible = false;
                        GrdPrd.Visible = false;
                        GrpBin.Visible = false;                        
                        if (DtData2.Rows.Count >= 1)
                        {
                            FillReasonGrid(DtData2, "DtData2");
                        }
                        MainVisibleStatus("Disable", this);
                    }
                }
                else
                {
                    GrdJobcard.CurrentRow.Cells[12].ReadOnly = true;
                }
                if (Convert.ToDouble(GrdJobcard.CurrentRow.Cells[16].Value) > 0 && Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 17)
                    {
                        TxtInnProdNo.Text = TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text;
                        TxtInnProdDate.Text = TxtEntryDt.Text;
                        TxtInnRwQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[16].Value);
                        GrpRwReason.Visible = true;
                        GrpPart.Visible = false;
                        GrdPart.Visible = false;
                        GrdPrd.Visible = false;
                        GrpBin.Visible = false;
                        if (DtData4.Rows.Count >= 1)
                        {
                            FillRewReasonGrid(DtData4, "DtData4");
                        }
                        MainVisibleStatus("Disable", this);                    
                    }
                }
                if (Convert.ToDouble(GrdJobcard.CurrentRow.Cells[18].Value) > 0 && Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 19)
                    {
                        TxtProdNo.Text = TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text;
                        TxtProdDate.Text = TxtEntryDt.Text;
                        TxtInnRejQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[18].Value);
                        GrpRejReason.Visible = true;
                        GrpPart.Visible = false;
                        GrdPart.Visible = false;
                        GrdPrd.Visible = false;
                        GrpBin.Visible = false;

                        //GrpRejReason.Width = 550;
                        //GrpRejReason.Height = 350;
                        //GrpRejReason.Left = (this.Width / 2) - (GrpRejReason.Width / 2);
                        //GrpRejReason.Top = (this.Height / 3) - (GrpRejReason.Height / 3);

                        if (DtData5.Rows.Count >= 1)
                        {
                            FillRejReasonGrid(DtData5, "DtData5");
                        }
                        MainVisibleStatus("Disable", this);
                    }
                }
                if (Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value) != "")
                {
                    //string b = SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value));
                    string b = SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "OpNo","10");

                    int opno = Convert.ToInt16(SW.SWGet_NameTwo("OpNo", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
                    if (Convert.ToInt16(b)==1)
                    {
                        if (opno == 10 &&  string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[21].Value)))
                        {
                            MessageBox.Show("LotNo Should Be Must", SW.strCompanyName);
                            return;
                        }
                    }
  

                    if (b == null || b == "") b = "0";
                    int a = Convert.ToInt16(b);
                    if (a == 1)
                    {
                        if (GrdJobcard.CurrentCell.ColumnIndex == 22)
                        {
                            TxtBinPrdNo.Text = TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text;
                            TxtBinPrdDate.Text = TxtEntryDt.Text;
                            TxtBinItemCode.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                            TxtBinItemName.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[5].Value);
                            TxtBinJobcard.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                            TxtBinPrdQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[14].Value);
                            TxtBinAccQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[15].Value);
                            TxtBinRWQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[16].Value);
                            TxtBinRJQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[18].Value);
                            TxtBinLotNo.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[21].Value);
                            txtMainItemCode.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                           
                            GrpRejReason.Visible = false;
                            GrpPart.Visible = false;
                            GrdPart.Visible = false;
                            GrdPrd.Visible = false;
                            GrpBin.Visible = true;

                            if (DtData6.Rows.Count >= 1)
                            {
                                FillBillGrid(DtData6, "DtData6");
                            }
                            MainVisibleStatus("Disable", this);

                            GrdBin.Columns[1].ReadOnly = false;
                        }
                    }
                }
                if (Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value) !="" && Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 23)
                    {

                            TxtToolPrdNo.Text = TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text;
                            TxtToolPrdDate.Text = TxtEntryDt.Text;
                            TxtToolItemCode.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                            TxtToolItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtToolItemCode.Text);
                            TxtToolJobCardNo.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                            TxtToolQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[14].Value);
                            GrpRejReason.Visible = false;
                            GrpPart.Visible = false;
                            GrdPart.Visible = false;
                            GrdPrd.Visible = false;
                            GrpBin.Visible = false;
                            GrpTool.Visible = true;

                            if (DtData7.Rows.Count >= 1)
                            {
                                FillToolGrid(DtData7, "DtData7");
                            }
                            else
                            {
                                GrdTool.Rows.Clear();
                                DataTable D = new DataTable();
                                D = BL.PrdEntrySelect("Tool", "", "", "", "", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value), Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value));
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
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_Read()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                InnerDataDel(DtData1);

                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    DRow1 = DtData1.NewRow();
                    DRow1["ProductionNo"] = Convert.ToString(com);
                    DRow1["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    DRow1["JobCardNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    DRow1["PartNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                    DRow1["PartName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[2].Value);
                    DRow1["PartType"] = Convert.ToString(GrdJobcard.Rows[i].Cells[3].Value);
                    DRow1["RetItemCode"] = Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value);
                    DRow1["RetItemName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[5].Value);
                    DRow1["PrdType"] = Convert.ToString(GrdJobcard.Rows[i].Cells[6].Value);
                    DRow1["OperatorName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[7].Value);
                    DRow1["ToolName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[8].Value);
                    DRow1["StartTime"] = Convert.ToString(GrdJobcard.Rows[i].Cells[9].Value);
                    DRow1["EndTime"] = Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value);
                    DRow1["IdleHours"] = Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value);
                    DRow1["BalQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[13].Value);
                    DRow1["PrdQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[14].Value);
                    DRow1["AcceptQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[15].Value);
                    DRow1["ReworkQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[16].Value);
                    DRow1["RejectQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[18].Value);
                    DRow1["Uom"] = Convert.ToString(GrdJobcard.Rows[i].Cells[20].Value);
                    DRow1["LotNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[21].Value);
                    DRow1["Flag"] = Convert.ToString(GrdJobcard.Rows[i].Cells[23].Value);
                    DRow1["Remarks"] = Convert.ToString(GrdJobcard.Rows[i].Cells[28].Value);
                    DRow1["ProdHours"] = Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value);
                    DRow1["UPH"] = Convert.ToString(GrdJobcard.Rows[i].Cells[26].Value);
                    DRow1["UPM"] = Convert.ToString(GrdJobcard.Rows[i].Cells[27].Value);
                    DRow1["SINO"] = Convert.ToInt16(i + 1);
                    DRow1["RowNo"] = Convert.ToInt16(i + 1);

                    DRow1["ScrapWeight"] = Convert.ToDouble (GrdJobcard.Rows[i].Cells[29].Value);
                    DRow1["ScrapCode"] = Convert.ToString(GrdJobcard.Rows[i].Cells[30].Value);
                    DRow1["Temperature"] = Convert.ToString(GrdJobcard.Rows[i].Cells[31].Value);
                    DRow1["OPNO"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[32].Value);
                  
                    DRow1["ExpectedCycleQty"] = Convert.ToDouble(GrdJobcard.Rows[i].Cells[33].Value);
                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
                }               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private bool AllowEntry()
        {
            bool ChkQty = true;
            for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
            {
                DataTable DtDataBom = new DataTable();
                double StockQty=0.00;
                string JobCardNo = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                string PartNo = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                string RetItemCode = Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value);
                double ProduceQty=Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                double OPno = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", RetItemCode, "", ""));
                String OpCode = SW.SWGetTblFld("OpCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", RetItemCode, "", "");
                double ChkOpNo = OPno - 10;
                string ChkRetItemCode = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", Convert.ToString(ChkOpNo), "", "");

                if (OPno > 10)
                {
                    DtDataBom = BL.PrdEntryBomSelect("EntryCheck", ChkRetItemCode, JobCardNo,"");
                    if (DtDataBom.Rows.Count == 0)
                    {
                        MessageBox.Show("Previous Operation not Completed");
                        GrdJobcard.Rows[i].Cells[14].Value = 0.00;
                        GrdJobcard.Rows[i].Cells[15].Value = 0.00;
                        GrdJobcard.Rows[i].Cells[16].Value = 0.00;
                        GrdJobcard.Rows[i].Cells[18].Value = 0.00;
                        ChkQty = false;
                    }
                    else
                    {
                        DtDataBom = BL.PrdEntryBomSelect("StockCheck", ChkRetItemCode, JobCardNo,"");
                        StockQty = Convert.ToDouble(DtDataBom.Rows[0]["Quantity"]);
                        if (ProduceQty > StockQty)
                        {
                            MessageBox.Show("Stock Qty in Previous Operation is: " + StockQty + "");
                            GrdJobcard.Rows[i].Cells[14].Value = 0.00;
                            GrdJobcard.Rows[i].Cells[15].Value = 0.00;
                            GrdJobcard.Rows[i].Cells[16].Value = 0.00;
                            GrdJobcard.Rows[i].Cells[18].Value = 0.00;
                            ChkQty = false;
                        }
                        else
                        {
                            ChkQty = true;
                        }
                    }
                }
            }
            return ChkQty;
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                string VntSchNo;
                VntSchNo =  TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        if ((DtData1.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & DtData1.Rows[j - 1]["MachineCode"].ToString() == MachineCode))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void InnerDataDelF2(DataTable DT1, String MachineCode)
        {
            try
            {
                string VntSchNo = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData1.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData1.Rows.Remove(DtData1.Rows[j - 1]);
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

        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                if (Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData1")
                    {
                        GrdJobcard.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData1.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)))
                            {
                                GrdJobcard.Rows.Add();
                                GrdJobcard.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["JobCardNo"].ToString();
                                GrdJobcard.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["PartNo"].ToString();
                                GrdJobcard.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["PartName"].ToString();
                                GrdJobcard.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["PartType"].ToString();
                                GrdJobcard.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["RetItemCode"].ToString();
                                GrdJobcard.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["RetItemName"].ToString();
                                GrdJobcard.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["PrdType"].ToString();
                                GrdJobcard.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["OperatorName"].ToString();
                                GrdJobcard.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["ToolName"].ToString();
                                if (Convert.ToString(DataTab.Rows[inti]["StartTime"]) == "")
                                {
                                    GrdJobcard.Rows[intr].Cells[9].Value = "";
                                }
                                else
                                {
                                    GrdJobcard.Rows[intr].Cells[9].Value = (Convert.ToDateTime(DataTab.Rows[inti]["StartTime"]).ToString("HH:mm:ss"));
                                }
                                //GrdJobcard.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["StartTime"].ToString();
                                //GrdJobcard.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["EndTime"].ToString();
                                if (Convert.ToString(DataTab.Rows[inti]["EndTime"]) == "")
                                {
                                    GrdJobcard.Rows[intr].Cells[10].Value = "";
                                }
                                else
                                {
                                    GrdJobcard.Rows[intr].Cells[10].Value = (Convert.ToDateTime(DataTab.Rows[inti]["EndTime"]).ToString("HH:mm:ss"));
                                }
                                GrdJobcard.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["IdleHours"].ToString();
                                GrdJobcard.Rows[intr].Cells[13].Value = DataTab.Rows[inti]["BalQty"].ToString();
                                GrdJobcard.Rows[intr].Cells[14].Value = DataTab.Rows[inti]["PrdQty"].ToString();
                                GrdJobcard.Rows[intr].Cells[15].Value = DataTab.Rows[inti]["AcceptQty"].ToString();
                                GrdJobcard.Rows[intr].Cells[16].Value = DataTab.Rows[inti]["ReworkQty"].ToString();
                                GrdJobcard.Rows[intr].Cells[18].Value = DataTab.Rows[inti]["RejectQty"].ToString();
                                GrdJobcard.Rows[intr].Cells[20].Value = DataTab.Rows[inti]["Uom"].ToString();
                                GrdJobcard.Rows[intr].Cells[21].Value = DataTab.Rows[inti]["LotNo"].ToString();
                                GrdJobcard.Rows[intr].Cells[23].Value = DataTab.Rows[inti]["Flag"].ToString();
                                GrdJobcard.Rows[intr].Cells[28].Value = DataTab.Rows[inti]["Remarks"].ToString();
                                GrdJobcard.Rows[intr].Cells[25].Value = DataTab.Rows[inti]["ProdHours"].ToString();
                                GrdJobcard.Rows[intr].Cells[26].Value = DataTab.Rows[inti]["UPH"].ToString();
                                GrdJobcard.Rows[intr].Cells[27].Value = DataTab.Rows[inti]["UPM"].ToString();
                                GrdJobcard.Rows[intr].Cells[29].Value = DataTab.Rows[inti]["ScrapWeight"].ToString();
                                GrdJobcard.Rows[intr].Cells[30].Value = DataTab.Rows[inti]["ScrapCode"].ToString();
                                GrdJobcard.Rows[inti].Cells[31].Value = DataTab.Rows[inti]["Temperature"].ToString();
                                GrdJobcard.Rows[inti].Cells[32].Value = DataTab.Rows[inti]["OPNO"].ToString();
                                GrdJobcard.Rows[inti].Cells[33].Value = DataTab.Rows[inti]["ExpectedCycleQty"].ToString();
                                intr += 1;
                            }
                        }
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

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                String PrdEntStMandatory = SW.SWGet_Name("PrdEntStMandatory", "Tbl_ProductionSettingScreen", "1", "1");
                if (PrdEntStMandatory == "YES")
                {
                    GrdJobcard.Tag = "SSSSSSSOOSSOOONOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    GrdJobcard.Tag = "SSSSSSSOOOOOOONOOOOOOOOOOOOOOOOOOO";
                }
                if (SW.SWGridValidate(GrdJobcard))
                {
                    Double ProdQty = 0, AccQty = 0, RewQty = 0, RejQty = 0, Idle = 0;
                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        ProdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                        if (TxtMachino.Text != "")
                        {
                            DataTable Dt = new DataTable();
                           string STime = Convert.ToString(GrdJobcard.Rows[i].Cells[9].Value);
                           string ETime = Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value);
                           Dt = BL.PrdEntrySelect("CheckSameMachineSamePRHours", "", STime, ETime, CmbShift.Text, TxtMachino.Text, TxtEntryDt.Text);
                            //int Row=Dt.Rows.Count;
                            //if (Dt.Rows.Count > 0)
                            //{
                            //    if (Convert.ToString(Dt.Rows[0]["Count"]) == "1")
                            //    {
                            //        MessageBox.Show("PRODUCTION ENTRY ALREADY ENTERED FOR THIS MACHINE ON THIS SHIFT HOURS", SW.strCompanyName);
                            //        return;
                            //    }
                            //}

                        }
                       /*DateTime STime1 = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                        DateTime ETime1 = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                        DataTable Dt1 = new DataTable();
                        Dt1 = BL.PrdEntrySelect("CheckShiftHours", "", "", "", CmbShift.Text, TxtMachino.Text, TxtEntryDt.Text);
                        int Row1 = Dt1.Rows.Count;
                            if (Dt1.Rows.Count > 0)
                            {
                                DateTime ShiftSthr, ShiftEndHr;
                                ShiftSthr = Convert.ToDateTime(Dt1.Rows[0]["StartTime"]);
                                ShiftEndHr = Convert.ToDateTime(Dt1.Rows[0]["EndTime"]);
                                if (STime1 < ShiftSthr || STime1 > ShiftEndHr || ETime1 > ShiftEndHr)
                                {
                                    MessageBox.Show("SHIFT HOURS IS MISMATCHING", SW.strCompanyName);
                                    return;
                                }
                              
                            }*/
                        if ((SW.STRndFormatNo(ProdQty, 6) > SW.STRndFormatNo((AccQty + RewQty + RejQty), 6)) || (SW.STRndFormatNo(ProdQty, 6) < SW.STRndFormatNo((AccQty + RewQty + RejQty), 6)))
                        {
                            MessageBox.Show("Production Quantity should not be match with sum of other quantity in Row No:" + (i + 1), SW.strCompanyName);
                            goto Skip;
                        }

                        if (Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value) != "" && Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value).ToString() != "00:00:00")
                        {
                            if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) != null)
                            {
                                if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == "")
                                {
                                    MessageBox.Show("Idle Reason Code should not be Empty", SW.strCompanyName);
                                    return;
                                }
                            }

                        }
                        if (Convert.ToString(GrdJobcard.Rows[i].Cells[16].Value) != "" && (Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value))!= 0)
                        {
                            if (Convert.ToString(GrdRw.Rows[i].Cells[0].Value) != null)
                            {
                                if (Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == "")
                                {
                                    MessageBox.Show("Rework Reason Code should not be Empty", SW.strCompanyName);
                                    return;
                                }
                            }

                        }

                        //if (Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value) != "" && (Convert.ToDouble(GrdJobcard.Rows[i].Cells[11].Value)) != 0)
                        //new
                        //if (Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value) != "" && (Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value)) != "00:00:00")
                        //{
                        //    if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) != null)
                        //    {
                        //        if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == "")
                        //        {
                        //            MessageBox.Show("Idle Reason Code should not be Empty", SW.strCompanyName);
                        //            return;
                        //        }
                        //    }

                        //}
                        if (Convert.ToString(GrdJobcard.Rows[i].Cells[18].Value) != "" && (Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value)) != 0.00)
                        {
                            if (Convert.ToString(GrdRej.Rows[i].Cells[0].Value) != null)
                            {
                                if (Convert.ToString(GrdRej.Rows[i].Cells[0].Value) == "")
                                {
                                    MessageBox.Show("Rejection Reason Code should not be Empty", SW.strCompanyName);
                                    return;
                                }
                            }

                        }
                      

                        String ShiftType = (SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                       
                        
                        if (ShiftType == "1")
                        {

                             ShiftName = (SW.SWGet_Name("ShiftName", "Tbl_shift", "NightShift", ShiftType));
                        }
                        //  String ShiftType1 = (SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                        if (ShiftType == "0")
                        {
                            if (Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value) > Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value))
                            {
                                MessageBox.Show("EndTime  should not be Less than Start Time", SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                                return;
                            }
                        }

                        else if (ShiftType == "1")
                        {
                            DateTime ST = Convert.ToDateTime(Convert.ToDateTime((GrdJobcard.Rows[i].Cells[9].Value)).ToString("HH:mm:ss tt"));//12 hours format
                            DateTime ET = Convert.ToDateTime(Convert.ToDateTime((GrdJobcard.Rows[i].Cells[10].Value)).ToString("hh:mm:ss tt"));//24 hours format

                            //DateTime ST=Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                            //DateTime ET=Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                          //  DateTime ST = Convert.ToDateTime(strMinFormat); 
                          //  Convert.ToDateTime((GrdJobcard.Rows[i].Cells[9].Value).ToString("HH:mm:ss tt"));
                          //  DateTime ET = strMaxFormat;
                            if (((ST < ET) && (ST > ET || ST < ET)) || (ST > ET && ST < ET))
                            {
                                //if (ST < 00:00:00)
                                //{
                                    if (Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value) > Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value))
                                    {
                                        MessageBox.Show("Start Time should not be less than EndTime", SW.strCompanyName);
                                        GrdJobcard.Rows[i].Cells[9].Value = "00:00:00";
                                        return;
                                    }
                               // }
                            }
                        }
                            
                                
                        //else if (ShiftType == "1")
                        //{
                        //    if (Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value) < Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value))
                        //    {
                        //        MessageBox.Show("Start Time should not be less than EndTime", SW.strCompanyName);
                        //        GrdJobcard.Rows[i].Cells[9].Value = "00:00:00";
                        //        return;
                        //    }
                        //}
                        if (MdlAuto.CompanyName == "ESCON")
                        {
                            //if (GrdJobcard.CurrentCell.ColumnIndex == 11)
                            //{
                                String prd, prd1, prd2;// = "0";
                                //String prd1 = "0";
                                //String prd2 = "0";
                                double OT = 0.00;
                                double OT1 = 0.00;
                                double OT2 = 0.00;
                                for (int j = 0; j < GrdJobcard.RowCount - 1; j++)
                                {
                                    prd = Convert.ToString(GrdJobcard.Rows[j].Cells[25].Value);
                                    string[] sps;
                                    sps = prd.Split(":".ToCharArray());
                                    prd = sps[0];
                                    prd1 = sps[1];
                                    prd2 = sps[2];
                                    OT = int.Parse(prd);
                                    OT1 = int.Parse(prd1);
                                    OT2 = int.Parse(prd2);
                                    if (OT < 0 || OT1 < 0 || OT2 < 0)
                                    {
                                        MessageBox.Show("Idle Hours Should Not be Greater Than Production Hours");
                                        return;
                                    }

                                }
                            }
                       // }
                    }
                    DataTable_Read();
                    //if (AllowEntry() == false)
                    //{
                    //    return;
                    //}
                    GrdPrd.Visible = true;
                    GrpPart.Visible = false;
                    GrpIdle.Visible = false;
                    GrdPart.Visible = true;
                    MainVisibleStatus("Enable", this);
                    groupBox1.Visible = true;
                    groupBox2.Visible = true;
                    groupBox3.Visible = true;
                    lblhelp.Visible = false;
                    lblhelp1.Visible = false;
                    lbldate.Visible = false;
                    LblInsRow.Visible = false;
                    LblDelRow.Visible = false;

                //BtnProcess_Click(sender, e);

                Skip:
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdPrd.Visible = true;
                GrdPart.Visible = true;
                GrpPart.Visible = false;
                GrpIdle.Visible = false;
                GrpBin.Visible = false;
                MainVisibleStatus("Enable", this);
                groupBox1.Visible = true;
                groupBox2.Visible = true;
                groupBox3.Visible = true;
                lblhelp.Visible = false;
                lblhelp1.Visible = false;
                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
                GrdPart.Rows.Clear();
                SqlConnection con;
                con = SW.SwotConnection();
                StrSql = "Delete From Tbl_TempProd";
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                SDA.Fill(DS, "Tbl_TempProd");
                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //Cmbjobcardtype.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnOkIdle_Click(object sender, EventArgs e)
        {
            String totidletime="";
            try
            {
               
                DateTime IdelTime, counttime;
                counttime = Convert.ToDateTime(GrdReason.Rows[0].Cells[2].Value);
                GrdJobcard.CurrentRow.Cells[11].Value = Convert.ToDateTime(GrdJobcard.CurrentRow.Cells[11].Value).ToString("HH:mm:ss");

               IdelTime = Convert.ToDateTime(GrdJobcard.CurrentRow.Cells[11].Value);

               DataTable DtDatidle = new DataTable();
               DataRow DRow = null;
               DtDatidle.Columns.Add(new DataColumn("Timess", typeof(string)));               

              

                for (int i = 0; i < GrdReason.Rows.Count - 1; i++)
                {
               

                    if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdReason.Rows[i].Cells[2].Value = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss"); 
                        GrdReason.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        GrdReason.Rows[i].Cells[2].Value = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                        counttime = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value);
                        
                    }
                    DRow = DtDatidle.NewRow();
                    DRow["Timess"] = Convert.ToDateTime(GrdReason.Rows[i].Cells[2].Value).ToString("HH:mm:ss");
                    DtDatidle.Rows.Add(DRow);
                   

                     

                }
                DataTable dt = new DataTable();
                dt = BL.PrdEntryIdleSelect(DtDatidle);
                if (dt.Rows.Count > 0)
                {

                    totidletime = Convert.ToDateTime(dt.Rows[0]["timess"]).ToString("HH:mm:ss");
                      
                }

                GrdJobcard.CurrentRow.Cells[11].Value = Convert.ToDateTime(totidletime).ToString("HH:mm:ss");
                IdelTime = Convert.ToDateTime(GrdJobcard.CurrentRow.Cells[11].Value);
                if (Convert.ToDateTime(IdelTime).ToString("HH:mm:ss") == totidletime.ToString())
                {
                    DataTable_Reason();
                    GrdPrd.Visible = false;
                    GrpPart.Visible = true;
                    GrpIdle.Visible = false;
                    GrdPart.Visible = false;
                    lblhelp.Visible = false;
                    lblhelp1.Visible = false;
                    lbldate.Visible = false;
                    LblInsRow.Visible = false;
                    LblDelRow.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Idle Hours::" + Convert.ToDateTime(IdelTime).ToString("HH:mm:ss"), SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdReason.CurrentRow.Cells[2].Selected = true;
                }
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

        private void BtnCancelIdle_Click(object sender, EventArgs e)
        {
            try
            {
                GrdPrd.Visible = false;
                GrpPart.Visible = true;
                GrpIdle.Visible = false;
                GrdPart.Visible = false;
                GrpBin.Visible = false;
                GrdReason.Rows.Clear();
                lblhelp.Visible = false;
                lblhelp1.Visible = false;
                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_Reason()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                ReasonDataDel(DtData2);

                for (int i = 0; i < GrdReason.RowCount - 1; i++)
                {
                    DRow2 = DtData2.NewRow();
                    DRow2["ProductionNo"] = Convert.ToString(com);
                    DRow2["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    DRow2["JobCardNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    DRow2["PartNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                    DRow2["RetItemCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    DRow2["ReasonCode"] = Convert.ToString(GrdReason.Rows[i].Cells[0].Value);
                    DRow2["ReasonName"] = Convert.ToString(GrdReason.Rows[i].Cells[1].Value);
                    DRow2["IdleHours"] = Convert.ToString(GrdReason.Rows[i].Cells[2].Value);
                    DRow2["SINO"] = Convert.ToInt16(i + 1);
                    DRow2["RowNo"] = Convert.ToInt16(GrdJobcard.CurrentCell.RowIndex + 1);
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_RewReason()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                RewReasonDataDel(DtData4);
                for (int i = 0; i < GrdRw.RowCount - 1; i++)
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["ProductionNo"] = Convert.ToString(com);
                    DRow4["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    DRow4["JobCardNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    DRow4["PartNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                    DRow4["RetItemCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    DRow4["ReasonCode"] = Convert.ToString(GrdRw.Rows[i].Cells[0].Value);
                    DRow4["ReasonName"] = Convert.ToString(GrdRw.Rows[i].Cells[1].Value);
                    DRow4["Quantity"] = Convert.ToString(GrdRw.Rows[i].Cells[2].Value);
                    DRow4["SINO"] = Convert.ToInt16(i + 1);
                    DRow4["RowNo"] = Convert.ToInt16(GrdJobcard.CurrentCell.RowIndex + 1);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_RejReason()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                RejReasonDataDel(DtData5);

                for (int i = 0; i < GrdRej.RowCount - 1; i++)
                {
                    DRow5 = DtData5.NewRow();
                    DRow5["ProductionNo"] = Convert.ToString(com);
                    DRow5["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    DRow5["JobCardNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    DRow5["PartNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                    DRow5["RetItemCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    DRow5["ReasonCode"] = Convert.ToString(GrdRej.Rows[i].Cells[0].Value);
                    DRow5["ReasonName"] = Convert.ToString(GrdRej.Rows[i].Cells[1].Value);
                    DRow5["Quantity"] = Convert.ToString(GrdRej.Rows[i].Cells[2].Value);
                    DRow5["Type"] = Convert.ToString(GrdRej.Rows[i].Cells[3].Value);
                    DRow5["SINO"] = Convert.ToInt16(i + 1);
                    DRow5["RowNo"] = Convert.ToInt16(GrdJobcard.CurrentCell.RowIndex + 1);
                    DtData5.Rows.Add(DRow5);
                    DtAllocate5 = DtData5;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DataTable_Bin()
        {
            try
            {
                string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                BinDataDel(DtData6);

                for (int i = 0; i < GrdBin.RowCount - 1; i++)
                {
                    DRow6 = DtData6.NewRow();
                    DRow6["ProductionNo"] = Convert.ToString(com);
                    DRow6["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    DRow6["JobCardNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    DRow6["Partno"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                    DRow6["RetItemCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    DRow6["ProductionQty"] = TxtBinPrdQty.Text;
                    DRow6["AcceptedQty"] = TxtBinAccQty.Text;
                    DRow6["BarCode"] = Convert.ToString(GrdBin.Rows[i].Cells[0].Value);
                    DRow6["Quantity"] = Convert.ToString(GrdBin.Rows[i].Cells[1].Value);
                    DRow6["BinRejQty"] = Convert.ToString(GrdBin.Rows[i].Cells[2].Value);
                    DRow6["SINO"] = Convert.ToInt16(i + 1);
                    DRow6["RowNo"] = Convert.ToInt16(GrdJobcard.CurrentCell.RowIndex + 1);
                    DtData6.Rows.Add(DRow6);
                    DtAllocate6 = DtData6;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                        if ((DtData2.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData2.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData2.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData2.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void RejReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                        if ((DtData5.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData5.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void BinDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                        if ((DtData6.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData6.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData6.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData6.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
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

        private void RewReasonDataDel(DataTable DT2)
        {
            try
            {
                string VntSchNo;
                VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                        string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                        if ((DtData4.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData4.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData4.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData4.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void ReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData2.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData2.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData2.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void RejReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData5.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData5.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void RewReasonDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData4.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData4.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData4.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void ReasonDataDelF2Out(DataTable DT2, String MachineCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData2.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData2.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData2.Rows.Remove(DtData2.Rows[j - 1]);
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

        private void RewReasonDataDelF2Out(DataTable DT2, String MachineCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData4.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData4.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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

        private void RejReasonDataDelF2Out(DataTable DT2, String MachineCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData5.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                        {
                            DtData5.Rows.Remove(DtData5.Rows[j - 1]);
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

        private void FillReasonGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData2")
                    {
                        GrdReason.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData2.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)) & (DtData2.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value)) & (DtData2.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)))
                            {
                                GrdReason.Rows.Add();
                                GrdReason.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdReason.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdReason.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IdleHours"].ToString();
                                intr += 1;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace stracce = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = stracce.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FillRewReasonGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData4")
                    {
                        GrdRw.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData4.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData4.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData4.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)) & (DtData4.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value)) & (DtData4.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)))
                            {
                                GrdRw.Rows.Add();
                                GrdRw.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRw.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRw.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                intr += 1;
                            }
                        }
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

        private void FillRejReasonGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdRej.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData5.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData5.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData5.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)) & (DtData5.Rows[inti]["PartNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value)) & (DtData5.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)))
                            {
                                GrdRej.Rows.Add();
                                GrdRej.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ReasonCode"].ToString();
                                GrdRej.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ReasonName"].ToString();
                                GrdRej.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdRej.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Type"].ToString();
                                intr += 1;
                            }
                        }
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

        private void FillBillGrid(DataTable DataTab, string st)
        {
            try
            {
                if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData6")
                    {
                        GrdBin.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        double z = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {

                            if ((DtData6.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData6.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData6.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)) & (DtData6.Rows[inti]["RetItemCode"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)))
                            {
                                GrdBin.Rows.Add();
                                GrdBin.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["BarCode"].ToString();
                                GrdBin.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Quantity"].ToString();
                                GrdBin.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["BinRejQty"].ToString();
                                z = z + Convert.ToDouble(GrdBin.Rows[intr].Cells[1].Value);
                                intr += 1;
                            }
                        }
                        TxtBinTotalQty.Text = z.ToString();
                        SW.SWRowHeaderNo(GrdBin);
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

        public void Callsearch(string _strOpt)
        {
            try
            {
                string Status, Part, JobCard;
                switch (_strOpt)
                {
                    case "LotNo":

                        SW.SWComSearch("USPS_ProductionCallsearch", "LotNo", "LotNo", CmbShift.Text, Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "", "", "", "", "", "", "");
                        break;

                    case "ProdItem":
                        SW.SWComSearch("USPS_ProductionCallsearch", "ProdItem", "ProdItem", TxtSProduct.Text, TxtSJobcard.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        //if (!string.IsNullOrEmpty(TxtSJobcard.Text) && !string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT B.PartNo,B.PartName,C.CustomerPartNo FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,Tbl_ItemHd c where A.ProductionNo = B.ProductionNo and B.PartNo=c.ItemCode and A.ProductionNo = '" + TxtSProduct.Text + "' and B.JobCardNo = '" + TxtSJobcard.Text + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "ProdItem", "B.PartNo", "B.PartName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo ", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSJobcard.Text) && string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT B.PartNo,B.PartName,C.CustomerPartNo FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,Tbl_ItemHd c where A.ProductionNo = B.ProductionNo and B.PartNo=c.ItemCode and B.JobCardNo = '" + TxtSJobcard.Text + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "ProdItem", "B.PartNo", "B.PartName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo ", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSJobcard.Text) && !string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT B.PartNo,B.PartName,C.CustomerPartNo FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,Tbl_ItemHd c where A.ProductionNo = B.ProductionNo and B.PartNo=c.ItemCode and A.ProductionNo = '" + TxtSProduct.Text + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "ProdItem", "B.PartNo", "B.PartName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo ", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSJobcard.Text) && string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT B.PartNo,B.PartName,C.CustomerPartNo FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,Tbl_ItemHd c where A.ProductionNo = B.ProductionNo and B.PartNo=c.ItemCode and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "ProdItem", "B.PartNo", "B.PartName", this, "where", "Item Code", "Item Name", "Asc", "C.CustomerPartNo", "Customer PartNo ", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        break;

                    case "PrdEntry":

                        SW.SWComSearch("USPS_ProductionCallsearch", "PrdEntry", "PrdEntry", TxtSItem.Text, TxtSJobcard.Text, SWOT_MFG.MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        //if (!string.IsNullOrEmpty(TxtSItem.Text) && !string.IsNullOrEmpty(TxtSJobcard.Text))
                        //{
                        //    String query = "SELECT DISTINCT A.ProductionNo,A.ProductionDate,A.Shift FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B where A.ProductionNo = B.ProductionNo and B.PartNo = '" + TxtSItem.Text + "' and B.JobCardNo = '" + TxtSJobcard.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "PrdEntry", "A.ProductionNo", "A.ProductionDate", this, "where", "Production No", "Production Date", "desc", "A.Shift", "Shift", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSItem.Text) && string.IsNullOrEmpty(TxtSJobcard.Text))
                        //{
                        //    String query = "SELECT DISTINCT A.ProductionNo,A.ProductionDate,A.Shift FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B where A.ProductionNo = B.ProductionNo and B.PartNo = '" + TxtSItem.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "PrdEntry", "A.ProductionNo", "A.ProductionDate", this, "where", "Production No", "Production Date", "desc", "A.Shift", "Shift", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSItem.Text) && !string.IsNullOrEmpty(TxtSJobcard.Text))
                        //{
                        //    String query = "SELECT DISTINCT A.ProductionNo,A.ProductionDate,A.Shift FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B where A.ProductionNo = B.ProductionNo and B.JobCardNo = '" + TxtSJobcard.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "PrdEntry", "A.ProductionNo", "A.ProductionDate", this, "where", "Production No", "Production Date", "desc", "A.Shift", "Shift", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSItem.Text) && string.IsNullOrEmpty(TxtSJobcard.Text))
                        //{
                        //    String query = "SELECT DISTINCT A.ProductionNo,A.ProductionDate,A.Shift FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B where A.ProductionNo = B.ProductionNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "PrdEntry", "A.ProductionNo", "A.ProductionDate", this, "where", "Production No", "Production Date", "desc", "A.Shift", "Shift", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        break;

                    case "PartNo":
                        SW.SWComSearch("USPS_ProductionCallsearch", "PartNo", "PartNo", TxtMachino.Text, "", "", "", "", "", "", "", "");
                        //SW.SWComSearch("select PartCode,PartName from Tbl_MacMapping where MachineCode='" + TxtMachino.Text + "' ", "PartNo", "PartCode", "PartName", this, "where", "Product Code", "Product Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;


                    
                    case "Machine":
                        SW.SWComSearch("USPS_ProductionCallsearch", "Machine", "Machine", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        ////SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReturnCode":
                        JobCard = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        Part = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                        Status = Convert.ToString(GrdJobcard.CurrentRow.Cells[3].Value);
                        String Location = TxtLocationCode.Text;
                        SW.SWComSearch("USPS_ProductionCallsearch", "ReturnCode", "ReturnCode", JobCard, Part, Status, Location, "", "", "", "", "");
                        //SW.SWComSearch("select distinct A.OpNo,A.RetItemCode,A.RetItemName from Tbl_FlowProcessDt a where  A.Status='" + Status + "' and A.ItemCode='" + Part + "' and A.RetItemCode Not in(select distinct RetItemCode from Tbl_TempProd) and a.Location in('Inhouse','Both') ", "ReturnCode", "A.OpNo", "A.RetItemCode", this, "where", "Operation No", "ReturnItem Code", "Asc", "A.RetItemName", "ReturnItem Name", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct a.OpNo,a.RetItemCode,a.RetItemName,a.Qty  from(select distinct b.OpNo,a.RetItemCode,a.RetItemName,a.Qty,b.NCPB from ViwJobCardProdPndNew a,Tbl_FlowProcessDt b where a.RetItemCode=b.RetItemCode and b.NCPB>0  and a.JobCardNo='" + JobCard + "' and a.ItemCode='" + Part + "' and b.Status='" + Status + "')a", "RetitemBranch", "a.OpNo", "a.RetItemCode", this, "where", "Operation No", "ReturnItem Code", "Asc", "a.RetItemName", "ReturnItem Name", "a.Qty", "Pending Qty", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ReworkReturnCode":
                        JobCard = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        Part = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                        Status = Convert.ToString(GrdJobcard.CurrentRow.Cells[3].Value);
                        SW.SWComSearch("USPS_ProductionCallsearch", "ReworkReturnCode", "ReworkReturnCode", TxtLocationCode.Text,JobCard, Part, Status, "", "", "", "", "");
                       // SW.SWComSearch("select distinct a.JobCardNo,a.PartCode,a.ItemName,a.Qty,a.OperationName from ViwProductionRework a,Tbl_FlowProcessDt b where a.PartCode=b.RetItemCode and a.LocationCode='" + TxtLocationCode.Text + "'  and a.JobCardNo='" + JobCard + "' and a.MainItem='" + Part + "' and b.Status='" + Status + "'", "ReworkReturnCode", "a.JobCardNo", "a.PartCode", this, "where", "Jobcard No", "ReturnItem Code", "Asc", "a.ItemName", "ReturnItem Name", "a.Qty", "Pending Qty", "a.OperationName", "Operation Name", "", "", "", "", "", 0, "");
                        break;

                    case "RetitemBranch":
                        //SW.SWComSearch(" select distinct B.RetItemCode,b.RetItemName from ViewProEntBranchPending A,Tbl_STOutwardDt b where a.jobcardNo=b.JobCardNo and a.ItemCode=b.ItemCode and  A.JobCardNo='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) + "' and A.ItemCode='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value) + "'", "RetitemBranch", "b.RetItemCode", "b.RetItemName", this, "", "ReturnItem Code", "ReturnItem Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct d.RetItemCode,d.RetItemName from ViewProEntBranchPending a,Tbl_STOutwardDt b,Tbl_STOutwardOp c,Tbl_FlowProcessDt d where a.jobcardNo=b.JobCardNo and a.ItemCode=b.ItemCode and b.OutwardNo=c.OutwardNo and b.ItemCode=c.ItemCode and a.ItemCode=d.ItemCode and b.ItemCode=d.ItemCode and c.OperationCode=d.OpCode and a.JobCardNo='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) + "' and a.ItemCode='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value) + "' and d.Status='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[3].Value) + "'", "RetitemBranch", "d.RetItemCode", "d.RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select distinct a.RetItemCode,a.RetItemName,a.PndQty from ViewProEntBranchPending a where a.JobCardNo='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) + "' and a.ItemCode='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value) + "' and a.Status='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[3].Value) + "'", "RetitemBranch", "a.RetItemCode", "a.RetItemName", this, "where", "ReturnItem Code", "ReturnItem Name", "Asc", "a.PndQty", "Pending Qty", "", "", "", "", "", "", "", "", "", 0, "");

                        SW.SWComSearch("USPS_ProductionCallsearch", "RetitemBranch", "RetitemBranch", Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value), Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), Convert.ToString(GrdJobcard.CurrentRow.Cells[3].Value), "", "", "", "", "", "");
                        //SW.SWComSearch("select distinct b.OpNo,a.RetItemCode,a.RetItemName,a.PndQty from ViewProEntBranchPending a,Tbl_FlowProcessDt b where a.RetItemCode=b.RetItemCode and a.JobCardNo='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) + "' and a.ItemCode='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value) + "' and a.Status='" + Convert.ToString(GrdJobcard.CurrentRow.Cells[3].Value) + "'", "RetitemBranch", "b.OpNo", "a.RetItemCode", this, "where", "Operation No", "ReturnItem Code", "Asc", "a.RetItemName", "ReturnItem Name", "a.PndQty", "Pending Qty", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Operator":

                        SW.SWComSearch("USPS_ProductionCallsearch", "Operator", "Operator", "", "", "", "", "", "", "", "", "");
                        //SW.SWComSearch("select EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "Operator", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "JobCard":
                    //    if (CmbProdType.Text == "FG")
                    //    {
                    //        if (CboType.Text == "FG")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Loose")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Looses' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Looses' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        if (CboType.Text == "NPD")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='NPD' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Sub Assembly")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and a.Flag='Sub' and b.JCStatus=0 and b.ProductType='FG' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and a.Flag='Sub' and b.JCStatus=0 and b.ProductType='FG' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "", "", "", 0, "");
                    //        }
                    //        else
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "", "", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //    }
                    //    else if (CmbProdType.Text == "Loose")
                    //    {
                    //        if (CboType.Text == "FG")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCadQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCadQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Sub Assembly")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Sub' and b.JCStatus=0 and b.ProductType='Loose' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Sub' and b.JCStatus=0 and b.ProductType='Loose' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "", "", "", 0, "");
                    //        }
                    //        if (CboType.Text == "NPD")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='NPD' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Loose")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='Loose' and b.JCStatus=0 and b.Flag='Main' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.BomQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='Loose' and b.JCStatus=0 and b.Flag='Main' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.BomQty", "JobCard Qty", "", "", "", 0, "");
                    //        }
                    //    }
                    //    else if (CmbProdType.Text == "Sub Assembly")
                    //    {
                    //        if (CboType.Text == "FG")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCadQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Sub Assembly' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCadQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Sub Assembly")
                    //        {
                    //            //and b.ProductType='Sub Assembly'
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Sub' and b.JCStatus=0 and b.ProductType='Loose' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Sub' and b.JCStatus=0  and a.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "", "", "", 0, "");
                    //        }
                    //        if (CboType.Text == "NPD")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='NPD' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Loose")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='Loose' and b.JCStatus=0 and b.Flag='Main' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.BomQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='Loose' and b.JCStatus=0 and b.Flag='Main' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.BomQty", "JobCard Qty", "", "", "", 0, "");
                    //        }
                    //    }
                    //    else if (CmbProdType.Text == "NPD")
                    //    {
                    //        if (CboType.Text == "FG")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        if (CboType.Text == "NPD")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='NPD' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Loose")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Looses' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='Looses' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else if (CboType.Text == "Sub Assembly")
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and a.Flag='Sub' and b.JCStatus=0 and b.ProductType='FG' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "a.Qty", "Pending Qty", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and a.Flag='Sub' and b.JCStatus=0 and b.ProductType='FG' and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "", "", "", 0, "");
                    //        }
                    //        else
                    //        {
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "", "", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //    }
                    //    break;
                    case "JobCard":
                        if (CmbProdType.Text == "FG")
                        {
                            SW.SWComSearch("USPS_ProductionCallsearch", "JobCardFG", "JobCard", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,b.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and a.JobcardNo in (select distinct JobCardNo from Tbl_MatReqDt) ", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,b.CustomerPartNo from ViwJobCardProdPndNew(nolock) a,ViwJobCard(nolock)   b where  a.JobCardNo=b.SubAssJobCardNo   and b.ProductType='FG' and b.JCStatus=0 ", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "a.Qty", "JobCard Qty", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");


                        }

                        else if (CmbProdType.Text == "Sub Assembly")
                        {
                            SW.SWComSearch("USPS_ProductionCallsearch", "JobCardSubAssembly", "JobCard", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                            //string ss = " select a.* from ( select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName as MainItemName,b.JobCardQty,b.CustomerPartNo  from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo  and b.Flag='Main' and b.JCStatus=0  and b.ProductType='Sub Assembly' union select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName as  MainItemName ,b.JobCardQty,b.CustomerPartNo  from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo  and b.Flag<>'Main' and b.JCStatus=0 and a.JobcardNo in (select distinct JobCardNo from Tbl_MatReqDt  ) as a ";
                            //string ss = " select a.* from ( select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName as MainItemName,b.JobCardQty,b.CustomerPartNo  from ViwJobCardProdPndNew(nolock) a,ViwJobCard(nolock) b where a.JobCardNo=b.SubAssJobCardNo   and b.JCStatus=0  and b.ProductType='Sub Assembly') as a ";

                            //SW.SWComSearch(ss, "JobCard", "a.JobCardNo", "a.ItemCode", this, "", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "a.JobCardNo", "Main JobCardNo", "a.MainItemName", "Main ItemName", "a.JobCardQty", "JobCard Qty", "a.CustomerPartNo ", "Customer Part No ", "", 0, "");

                        }

                        break;

                    //case "JobCard":
                    //    if (CmbProdType.Text == "FG")
                    //    {
                            
                    //            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty,a.Qty from ViwProductionPending a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and b.JobCardNo='" + txtSJobCardNo.Text + "'", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //            SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BOMQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 ", "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                            
                             
                    //    }
                         
                    //    else if (CmbProdType.Text == "Sub Assembly")
                    //    {
                    //        string ss = "select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo  and b.Flag='Main' and b.JCStatus=0  and b.ProductType='Sub Assembly' union select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardNo as MainJobCard,b.ItemName,b.JobCardQty from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo  and b.Flag<>'Main' and b.JCStatus=0 ";

                    //        SW.SWComSearch(ss, "JobCard", "a.JobCardNo", "a.ItemCode", this, "where", "SubJobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCardNo", "Main JobCardNo", "b.ItemName", "Main ItemName", "b.JobCardQty", "JobCard Qty", "", "", "", 0, "");
                            
                    //    }
                        
                    //    break;
                    case "JobCardTxt":
                        if (CmbProdType.Text == "FG")
                        {

                            SW.SWComSearch("USPS_ProductionCallsearch", "JobCardTxtFG", "JobCardTxt","", "", "", "", "", "", "", "", "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b  where  a.JobCardNo=b.SubAssJobCardNo and a.Flag='Main' and b.ProductType='FG'  and  b.JCStatus=0  and  right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty,c.CustomerPartNo from ViwProductionPending a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,c.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='FG' and b.JCStatus=0  ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        }
                       
                       
                        else if (CmbProdType.Text == "Sub Assembly")
                        {
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b  where  a.JobCardNo=b.SubAssJobCardNo and a.Flag='Main' and b.ProductType='Loose'   and  b.JCStatus=0  and  right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty,c.CustomerPartNo from ViwProductionPending a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0 and right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                            //and b.ProductType='Sub Assembly'
                            SW.SWComSearch("USPS_ProductionCallsearch", "JobCardTxtSubAssembly", "JobCardTxt", "", "", "", "", "", "", "", "", "");
                            //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,c.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo  and a.ItemCode=c.ItemCode and b.SubItemCode=c.ItemCode   and b.JCStatus=0  ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                        }
                        break;


                    //case "JobCardTxt":
                    //    if (CmbProdType.Text == "FG")
                    //    {
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b  where  a.JobCardNo=b.SubAssJobCardNo and a.Flag='Main' and b.ProductType='FG'  and  b.JCStatus=0  and  right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty,c.CustomerPartNo from ViwProductionPending a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                    //        SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,c.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='FG' and b.JCStatus=0  ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                    //    }
                    //    if (CmbProdType.Text == "NPD")
                    //    {
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b  where  a.JobCardNo=b.SubAssJobCardNo and a.Flag='Main' and b.ProductType='FG'  and  b.JCStatus=0  and  right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty,c.CustomerPartNo from ViwProductionPending a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='FG' and b.JCStatus=0 and right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                    //        SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,c.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='NPD' and b.JCStatus=0  ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (CmbProdType.Text == "Loose")
                    //    {
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b  where  a.JobCardNo=b.SubAssJobCardNo and a.Flag='Main' and b.ProductType='Loose'   and  b.JCStatus=0  and  right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty,c.CustomerPartNo from ViwProductionPending a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0 and right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                    //        SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,c.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0  ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (CmbProdType.Text == "Sub Assembly")
                    //    {
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty from ViwProductionPending a,ViwJobCard b  where  a.JobCardNo=b.SubAssJobCardNo and a.Flag='Main' and b.ProductType='Loose'   and  b.JCStatus=0  and  right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "", "", "", "", "", 0, "");
                    //        //SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,a.Qty,c.CustomerPartNo from ViwProductionPending a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.Flag='Main' and b.ProductType='Loose' and b.JCStatus=0 and right(b.JobCardno,9)='" + MdlAuto.StrAccYear + "' ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "a.Qty", "Pending Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", 0, "");
                    //        //and b.ProductType='Sub Assembly'
                    //        SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.BomQty,c.CustomerPartNo from ViwJobCardProdPndNew a,ViwJobCard b,Tbl_ItemHd c where a.JobCardNo=b.SubAssJobCardNo and a.ItemCode=c.ItemCode and b.SubItemCode=c.ItemCode and a.Flag='Sub'  and b.JCStatus=0  ", "JobCardTxt", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.BomQty", "JobCard Qty", "c.CustomerPartNo", "Customer Part No", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "JobCardOut":

                        SW.SWComSearch("USPS_ProductionCallsearch", "JobCardOut", "JobCardOut", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        //SW.SWComSearch("select distinct A.JobCardNo,A.ItemCode,A.ItemName,b.CustomerPartNo from ViewProEntBranchPending A,ViwItemAllDetails b where A.ItemCode=b.ItemCode and a.pndqty>0 ", "JobCardOut", "a.JobCardNo", "a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        break;


                    case "JobCardRework":
                        SW.SWComSearch("USPS_ProductionCallsearch", "JobCardRework", "JobCardRework", TxtLocationCode.Text, "", "", "", "", "", "", "", "");
                        // SW.SWComSearch("select JobCardNo,PartCode,PartName,ReworkQty from ViwProductionRework where right(JobCardno,9)='" + MdlAuto.StrAccYear + "'", "JobCardRework", "JobCardNo", "PartCode", this, "", "JobCard No", "Product Code", "Desc", "PartName", "Product Name", "ReworkQty", "Rework Qty", "", "", "", "", "", "", "", 0, "");
                        //SW.SWComSearch("select a.JobCardNo,a.MainItem,b.ItemName,a.Qty from ViwProductionRework a,Tbl_Itemhd b where a.MainItem=b.ItemCode and LocationCode='" + TxtLocationCode.Text + "'", "JobCardRework", "a.JobCardNo", "a.MainItem", this, "where", "JobCard No", "Product Code", "Desc", "b.ItemName", "Product Name", "a.Qty", "Rework Qty", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Tool":
                        SW.SWComSearch("USPS_ProductionCallsearch", "Tool", "Tool", "", "", "", "", "", "", "", "", "");
                       // SW.SWComSearch("select ToolCode,ToolName from Tbl_Tool", "Tool", "ToolCode", "ToolName", this, "", "Tool Code", "Tool Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        //SW.SWComSearch("select Itemcode,ItemName from Tbl_ToolMasterHd where 1=1", "Tool", "Itemcode", "ItemName", this, "", "Tool Code", "Tool Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "Reason":
                    //    SW.SWComSearch("select ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "Reason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Reason":
                        SW.SWComSearch("USPS_ProductionCallsearch", "Reason", "Reason", "", "", "", "", "", "", "", "", "");
                        //SW.SWComSearch("select ReasonCode,ReasonName from Tbl_Reason where ReasonType in ('Quality','Idle Reason')", "Reason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RejReason":
                        SW.SWComSearch("USPS_ProductionCallsearch", "RejReason", "RejReason", "", "", "", "", "", "", "", "", "");
                        //SW.SWComSearch("select ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "RejReason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "RewReason":
                        SW.SWComSearch("USPS_ProductionCallsearch", "RewReason", "RewReason", "", "", "", "", "", "", "", "", "");
                       // SW.SWComSearch("select ReasonCode,ReasonName from Tbl_Reason where ReasonType='Quality'", "RewReason", "ReasonCode", "ReasonName", this, "where", "Reason Code", "Reason Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":

                        SW.SWComSearch("USPS_ProductionCallsearch", "Location", "Location", "", "", "", "", "", "", "", "", "");
                        //String StrSql = "SELECT distinct A.LocationCode,A.LocationName FROM Tbl_Location A where 1=1";
                        //SW.SWComSearch(StrSql, "Location", "A.LocationCode", "A.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "SJobCard":
                        SW.SWComSearch("USPS_ProductionCallsearch", "SJobCard", "SJobCard", TxtSItem.Text, TxtSProduct.Text, MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, "", "", "", "");

                        //if (!string.IsNullOrEmpty(TxtSItem.Text) && !string.IsNullOrEmpty(TxtSProduct.Text))
                        ////{
                        //    String query = "SELECT DISTINCT B.JobCardNo,c.JobCardDate FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,ViwJobcard c where A.ProductionNo = B.ProductionNo and b.JobCardno=c.SubAssJobCardNo and B.PartNo = '" + TxtSItem.Text + "' and B.ProductionNo = '" + TxtSProduct.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "SJobCard", "B.JobCardNo", "c.JobCardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (!string.IsNullOrEmpty(TxtSItem.Text) && string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT DISTINCT B.JobCardNo,c.JobCardDate FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,ViwJobcard c where A.ProductionNo = B.ProductionNo and b.JobCardno=c.SubAssJobCardNo and B.PartNo = '" + TxtSItem.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "SJobCard", "B.JobCardNo", "c.JobcardDate", this, "where", "JobCard No", "JobCard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSItem.Text) && !string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT DISTINCT B.JobCardNo,c.JobCardDate FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,ViwJobcard c where A.ProductionNo = B.ProductionNo and b.JobCardno=c.SubAssJobCardNo and B.ProductionNo = '" + TxtSProduct.Text + "' and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "SJobCard", "B.JobCardNo", "c.JobcardDAte", this, "where", "JobCard No", "Jobcard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        //else if (string.IsNullOrEmpty(TxtSItem.Text) && string.IsNullOrEmpty(TxtSProduct.Text))
                        //{
                        //    String query = "SELECT DISTINCT B.JobCardNo,c.JobCardDate FROM Tbl_PrdEntHd A,Tbl_PrdEntJob B,ViwJobcard c where A.ProductionNo = B.ProductionNo and b.JobCardno=c.SubAssJobCardNo and A.AccYear='" + MdlAuto.StrAccYear + "' and A.ProductionDate Between Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)";
                        //    SW.SWComSearch(query, "SJobCard", "B.JobCardNo", "c.JobCardDate", this, "where", "JobCard No", "Jobcard Date", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //}
                        break;


                    case "BinNo":
                        int PrevOPNo = 0;
                        int OPno = 0;
                        string RCode;

                        if (Cmbjobcardtype.Text == "General")
                        {

                            OPno = Convert.ToInt16(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", txtMainItemCode.Text, "RetItemCode", TxtBinItemCode.Text, "", ""));
                            PrevOPNo = OPno - 10;   
                     
                        Repeat:
                            RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", txtMainItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                        string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", txtMainItemCode.Text, "OpNo", Convert.ToString(PrevOPNo), "", "");

                            if (OpType == "Secondary")
                            {
                                PrevOPNo = PrevOPNo - 10;
                                goto Repeat;
                            }

                            SW.SWComSearch("USPS_ProductionCallsearch", "SJobCard", "SJobCard", TxtLocationCode.Text, TxtBinJobcard.Text, RCode, "","", "", "", "", "");
                            //SW.SWComSearch("select BinNo ,Quantity from Tbl_PArtStock where  LocationCode='" + TxtLocationCode.Text + "' and  JobcardNo='" + TxtBinJobcard.Text + "'  and Itemcode='" + RCode + "' and  Quantity>0 ", "BinNo", "BinNo", "Quantity", this, "where", "Bin No", "Quantity", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                          
                            ////int IPStatus = Convert.ToInt16(SW.SWGetTblFld("InProcessInspection", "Tbl_FlowProcessDt", "ItemCode", txtMainItemCode.Text, "RetItemCode", RCode, "", ""));
                            ////if (IPStatus == 0)
                            ////{
                            ////    SW.SWComSearch("select BarCode,Quantity from Tbl_TmpPrdBinDetails where  JobcardNo='" + TxtBinJobcard.Text + "' and RetItemCode='" + RCode + "' ", "BinNo", "BarCode", "Quantity", this, "where", "Bin No", "Quantity", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            ////}

                            ////else
                            ////{
                            ////    SW.SWComSearch("select BinNo ,Quantity from Tbl_PArtStock where  LocationCode='" + TxtLocationCode.Text + "' and  JobcardNo='" + TxtBinJobcard.Text + "'  and Itemcode='" + RCode + "' and  Quantity>0 ", "BinNo", "BinNo", "Quantity", this, "where", "Bin No", "Quantity", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                            ////}
                        }
                        break;


                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    

                    case "ProdItem":
                        TxtSItem.Text = FrmViewNew.listvar;
                        TxtSItemName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        CmbProdType.Text = "FG";
                        Cmbjobcardtype.SelectedIndex = 0;
                        CmbShift.Focus();
                        break;

                    case "PrdEntry":
                        TxtSProduct .Text  = FrmViewNew.listvar;                      
                        break;

                    case "BinNo":
                        int RowCount = GrdBin.RowCount;

                        GrdBin.Columns[0].ReadOnly = false;
                        GrdBin.Columns[1].ReadOnly = false;
                        if ((GrdBin.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdBin, FrmViewNew.listvar, 0))
                            {
                                RowCount = GrdBin.RowCount;
                                GrdBin.Rows.Add();
                                GrdBin.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdBin.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdBin.Rows[RowCount - 1].Cells[1].Selected = true;
                                //GrdBin.CurrentCell = GrdBin.Rows[RowCount - 1].Cells[1];
                                
                            }
                            else
                            {
                                MessageBox.Show("BinNo Already Exists", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdBin, FrmViewNew.listvar, 0))
                            {
                                GrdBin.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                GrdBin.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                                GrdBin.CurrentRow.Cells[1].Selected = true;
                               // GrdBin.CurrentCell = GrdBin.CurrentRow.Cells[1];
                                 
                            }
                            else
                            {
                                MessageBox.Show("BinNo Already Exists", SW.strCompanyName);
                            }
                        }

                        //double z = 0.00;
                        //for (int i = 0; i <= GrdBin.Rows.Count-1; i++)
                        //{
                        //z = z + Convert.ToDouble(GrdBin.Rows[i].Cells[1].Value);                        
                        //SW.SWRowHeaderNo(GrdBin);
                        //TxtBinTotalQty.Text = z.ToString();
                        //}
                       
                        GrdBin.Columns[0].ReadOnly = false;
                        GrdBin.Columns[1].ReadOnly = false;

                        break;



                    case "SJobCard":
                        TxtSJobcard.Text = FrmViewNew.listvar;
                        break;

                    case "Machine":
                         RowCount = GrdPrd.RowCount;
                         if ((GrdPrd.CurrentCell.RowIndex + 1) == RowCount)
                         {
                             if (SW.SWGridCheckReapted(GrdPrd, FrmViewNew.listvar, 0))
                             {
                                 RowCount = GrdPrd.RowCount;
                               // single machine only allowed  next verion change 
                                // GrdPrd.Rows.Add();
                                 GrdPrd.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                 GrdPrd.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                                 GrdPrd.Rows[RowCount - 1].Cells[2].Selected = true;
                                 GrdPrd.CurrentCell = GrdPrd.Rows[RowCount - 1].Cells[2];
                             }
                             else
                             {
                                 MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                             }
                         }
                         else
                         {
                             if (SW.SWGridCheckReapted(GrdPrd, FrmViewNew.listvar, 0))
                             {
                                 GrdPrd.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                                 GrdPrd.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                                 GrdPrd.CurrentRow.Cells[2].Selected = true;
                                 GrdPrd.CurrentCell = GrdPrd.CurrentRow.Cells[2];
                             }
                             else
                             {
                                 MessageBox.Show("Machine Code Already Exists", SW.strCompanyName);
                             }
                         }
                        break;

                    case "JobCardTxt":

                        txtSJobCardNo.Text = FrmViewNew.listvar;
                        if (StrAction == "Save")
                        {
                            if (CmbProdType.Text == "FG" &&  CboType.Text =="")
                            {
                                CboType.Text = "FG";
                            }
                           
                        }
                        GrdJobcard.Rows.Clear();
                        break;
                   


                    case "JobCard":
                            RowCount = GrdJobcard.RowCount;
                            //if ((GrdJobcard.CurrentCell.RowIndex + 1) == RowCount)
                            //{


                                /// GrdJobcard.Rows.Add();
                                GrdJobcard.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                                GrdJobcard.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar1;
                                GrdJobcard.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar2;
                                GrdJobcard.Rows[RowCount - 1].Cells[13].Value = "0.0";
                                //if (CboType.Text == "FG")
                                //{
                                //    GrdJobcard.Rows[RowCount - 1].Cells[13].Value = FrmViewNew.ListSubVar3;
                                //}
                                //else if (CmbProdType.Text == "Loose" || CboType.Text == "Sub Assembly")
                                //{
                                //    GrdJobcard.Rows[RowCount - 1].Cells[13].Value = FrmViewNew.ListSubVar5;
                                //}

                                GrdJobcard.Rows[RowCount - 1].Cells[3].Value = "Finished";
                                GrdJobcard.Rows[RowCount - 1].Cells[20].Value = "NO";
                                GrdJobcard.Rows[RowCount - 1].Cells[3].Selected = true;
                                GrdJobcard.CurrentCell = GrdJobcard.Rows[RowCount - 1].Cells[3];
                           
                        break;


                    case "JobCardOut":
                        RowCount = GrdJobcard.RowCount;
                        GrdJobcard.Rows.Add();
                        GrdJobcard.Rows[RowCount - 1].Cells[0].Value = FrmViewNew.listvar;
                        GrdJobcard.Rows[RowCount - 1].Cells[1].Value = FrmViewNew.ListSubVar;
                        GrdJobcard.Rows[RowCount - 1].Cells[2].Value = FrmViewNew.ListSubVar1;
                        GrdJobcard.Rows[RowCount - 1].Cells[13].Value = "0.0";
                        //GrdJobcard.Rows[RowCount - 1].Cells[13].Value = FrmViewNew.ListSubVar2;
                        GrdJobcard.Rows[RowCount - 1].Cells[3].Value = "SemiFinished";
                        GrdJobcard.Rows[RowCount - 1].Cells[20].Value = "NO";
                        GrdJobcard.Rows[RowCount - 1].Cells[3].Selected = true;
                        GrdJobcard.CurrentCell = GrdJobcard.Rows[RowCount - 1].Cells[3];
                        break;
                    case "JobCardRework":
                        GrdJobcard.CurrentRow.Cells[0].Value = FrmViewNew.listvar;
                        GrdJobcard.CurrentRow.Cells[1].Value = FrmViewNew.ListSubVar;
                        GrdJobcard.CurrentRow.Cells[2].Value = FrmViewNew.ListSubVar1;
                        GrdJobcard.CurrentRow.Cells[3].Value = "SemiFinished";
                        break;


                    case "RetitemBranch":
                        
                        if (SW.SWGridCheckReaptedTwo(GrdJobcard, Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value), FrmViewNew.ListSubVar1, 0, 4))
                        {
                            GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                            GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                            GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                            GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                            GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                            GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                            GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                            string b = SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value));
                            if (b == null || b == "") b = "0";
                            int a = Convert.ToInt16(b);
                            if (a == 1)
                            {
                                GrdJobcard.CurrentRow.Cells[21].ReadOnly = false;
                            }
                            else
                            {
                                GrdJobcard.CurrentRow.Cells[21].ReadOnly = true;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                            return;
                        }
                        break;

                    case "ReturnCode":
                        String JobCard = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                        String PartNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                        String Type = "";
                        Type = SW.SWGet_Name("MainGroup", "ViwItem", "ItemCode", PartNo);
                        String Temp="";
                        Temp = SW.SWGetTblFld("Location", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                        if (Temp == "Both")
                        {
                            if (MessageBox.Show("This operation send to Subcontractor?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                GrdJobcard.CurrentRow.Cells[4].Value = "";
                                GrdJobcard.CurrentRow.Cells[5].Value = "";
                            }
                            else
                            {
                                if (GrdJobcard.RowCount > 2)
                                {
                                    int RowNo = GrdJobcard.CurrentCell.RowIndex;
                                    String RetItemCode = Convert.ToString(GrdJobcard.Rows[RowNo - 1].Cells[4].Value);
                                    if (Convert.ToString(GrdJobcard.Rows[RowNo - 1].Cells[21].Value) == "1")
                                    {
                                        if (Type == "SF")
                                        {
                                            PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                        }
                                        //if ((SW.ChkRepeatDataThree("Tbl_InpInspHd", "PartCode", PartNo, "JobCardNo", JobCard, "OperationCode", RetItemCode)) == true)
                                        //{
                                        //    MessageBox.Show("Complete the Inprocess Inspection for previous operation", SW.strCompanyName);
                                        //    return;
                                        //}
                                        //else
                                        {
                                            if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                            {
                                                GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                                GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                                GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                                GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                                GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                                GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                                GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                           //   GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                                GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                                GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                            }
                                            else
                                            {
                                                MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                                return;
                                            }
                                        }
                                    }
                                    else
                                    {
                                        if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                        {
                                            GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                            GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                            GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                            GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                            if (Type == "SF")
                                            {
                                                PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                            }
                                            GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                            GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                            GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                         // GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                            GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                        }
                                        else
                                        {
                                            MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                            return;
                                        }
                                    }
                                }
                                else
                                {
                                    Double OpNo = Convert.ToDouble(FrmViewNew.listvar);
                                    if (OpNo == 10)
                                    {
                                        if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                        {
                                            GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                            GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                            GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                            GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                            if (Type == "SF")
                                            {
                                                PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                            }
                                            GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                            GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                            GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                        //  GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                            GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                        }
                                        else
                                        {
                                            MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                            return;
                                        }
                                    }
                                    else
                                    {
                                        Double PreOpNo = OpNo - 10;
                                        String PreRetItem = "";
                                        if (Type == "SF")
                                        {
                                            PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                            PreRetItem = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", PreOpNo.ToString(), "", "");
                                        }
                                        else
                                        {
                                            PreRetItem = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", PreOpNo.ToString(), "", "");
                                        }
                                        String Flag = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", PreOpNo.ToString(), "", "");
                                        if (Flag == "1")
                                        {
                                            //if ((SW.ChkRepeatDataThree("Tbl_InpInspHd", "ItemCode", PartNo, "JobCardNo", JobCard, "OperationCode", PreRetItem)) == true)
                                            //{
                                            //    MessageBox.Show("Complete the Inprocess Inspection for previous operation", SW.strCompanyName);
                                            //    return;
                                            //}
                                            //else
                                            {
                                                if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                                {
                                                    GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                                    GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                                    GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                                    GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                                    GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                                    GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                                    GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                               //   GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                                    GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                                    GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                                }
                                                else
                                                {
                                                    MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                                    return;
                                                }
                                            }
                                        }
                                        else
                                        {
                                            if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                            {
                                                GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                                GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                                GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                                GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                                GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                                GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                                GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                           //   GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                                GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                                GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                            }
                                            else
                                            {
                                                MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                                return;
                                            }
                                        }

                                    }
                                }
                            }
                        }
                        else
                        {
                            if (GrdJobcard.RowCount > 2)
                            {
                                int RowNo = GrdJobcard.CurrentCell.RowIndex;
                                String RetItemCode = Convert.ToString(GrdJobcard.Rows[RowNo - 1].Cells[4].Value);
                                if (Convert.ToString(GrdJobcard.Rows[RowNo - 1].Cells[21].Value) == "1")
                                {
                                    if (Type == "SF")
                                    {
                                        PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                    }
                                    //if ((SW.ChkRepeatDataThree("Tbl_InpInspHd", "ItemCode", PartNo, "JobCardNo", JobCard, "OperationCode", RetItemCode)) == true)
                                    //{
                                    //    MessageBox.Show("Complete the Inprocess Inspection for previous operation", SW.strCompanyName);
                                    //    return;
                                    //}
                                    //else
                                    {
                                        if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                        {
                                            GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                            GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                            GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                            GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                            GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                            GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                            GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                       //   GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                            GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                        }
                                        else
                                        {
                                            MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                            return;
                                        }
                                    }
                                }
                                else
                                {
                                    if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                    {
                                        GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                        GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                        GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                        GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                        if (Type == "SF")
                                        {
                                            PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                        }
                                        GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                        GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                        GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                     // GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                        GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                        GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                    }
                                    else
                                    {
                                        MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                        return;
                                    }
                                }
                            }
                            else
                            {
                                Double OpNo = Convert.ToDouble(FrmViewNew.listvar);
                                if (OpNo == 10)
                                {
                                    if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                    {
                                        GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                        GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                        GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                        GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                        if (Type == "SF")
                                        {
                                            PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                        }
                                        GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                        GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                        GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                     // GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                        GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                        GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                    }
                                    else
                                    {
                                        MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                        return;
                                    }
                                }
                                else
                                {
                                    Double PreOpNo = OpNo - 10;
                                    String PreRetItem = "";
                                    if (Type == "SF")
                                    {
                                        PartNo = SW.SWGet_Name("ItemCode", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                                        PreRetItem = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", PreOpNo.ToString(), "", "");
                                    }
                                    else
                                    {
                                        PreRetItem = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", PreOpNo.ToString(), "", "");
                                    }
                                    String Flag = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", PreOpNo.ToString(), "", "");
                                    if (Flag == "1")
                                    {
                                        //if ((SW.ChkRepeatDataThree("Tbl_InpInspHd", "PartCode", PartNo, "JobCardNo", JobCard, "OperationCode", PreRetItem)) == true)
                                        //{
                                        //    MessageBox.Show("Complete the Inprocess Inspection for previous operation", SW.strCompanyName);
                                        //    return;
                                        //}
                                        //else
                                        {
                                            if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                            {
                                                GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                                GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                                GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                                GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                                GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                                GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                                GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                            //  GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                                GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                                GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                            }
                                            else
                                            {
                                                MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                                return;
                                            }
                                        }
                                    }
                                    else
                                    {
                                        if (SW.SWGridCheckReaptedTwo(GrdJobcard, JobCard, FrmViewNew.ListSubVar, 0, 4))
                                        {
                                            GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                                            GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                                            GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.listvar;
                                            GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                                            GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                                            GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                                            GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                                         // GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", FrmViewNew.ListSubVar, "", "");
                                            GrdJobcard.CurrentRow.Cells[6].Selected = true;
                                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                                        }
                                        else
                                        {
                                            MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                                            return;
                                        }
                                    }

                                }
                            }
                        }
                        FillTool();
                       
                        break;
                    case "ReworkReturnCode":
                        if (SW.SWGridCheckReaptedTwo(GrdJobcard, GrdJobcard.CurrentRow.Cells[0].Value.ToString(), FrmViewNew.ListSubVar, 0, 4))
                        {
                            GrdJobcard.CurrentRow.Cells[4].Value = FrmViewNew.ListSubVar;
                            GrdJobcard.CurrentRow.Cells[5].Value = FrmViewNew.ListSubVar1;
                           // GrdJobcard.CurrentRow.Cells[32].Value = FrmViewNew.ListSubVar4;
                            GrdJobcard.CurrentRow.Cells[32].Value = SW.SWGet_Name("OpNo", "Tbl_FlowProcessDt", "RetItemCode", FrmViewNew.ListSubVar);
                            GrdJobcard.CurrentRow.Cells[6].Value = "Production";
                            GrdJobcard.CurrentRow.Cells[13].Value = FrmViewNew.ListSubVar2;
                            GrdJobcard.CurrentRow.Cells[16].Value = "0.00";
                          //GrdJobcard.CurrentRow.Cells[18].Value = "0.00";
                            GrdJobcard.CurrentRow.Cells[21].Value = SW.SWGetTblFld("InprocessInspection", "Tbl_FlowProcessDt", "ItemCode", GrdJobcard.CurrentRow.Cells[1].Value.ToString(), "RetItemCode", FrmViewNew.ListSubVar, "", "");
                            GrdJobcard.CurrentRow.Cells[6].Selected = true;
                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[6];
                        }
                        else
                        {
                            MessageBox.Show("Return Item Code Already Exists", SW.strCompanyName);
                            return;
                        }
                        break;

                    case "Operator":
                        if (Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != "")
                        {
                            GrdJobcard.CurrentRow.Cells[7].Value = FrmViewNew.ListSubVar;
                            GrdJobcard.CurrentRow.Cells[9].Selected = true;
                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[9];
                        }
                        break;

                    case "Tool":
                        if (Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != "")
                        {
                            GrdJobcard.CurrentRow.Cells[8].Value = FrmViewNew.ListSubVar;
                            GrdJobcard.CurrentRow.Cells[9].Selected = true;
                            GrdJobcard.CurrentCell = GrdJobcard.CurrentRow.Cells[9];
                        }
                        break;

                    case "LotNo":

                        RowCount = GrdJobcard.RowCount;
                        GrdJobcard.CurrentRow.Cells[21].Value = FrmViewNew.listvar;
                        //GrdJobcard.Rows[RowCount - 1].Cells[21].Value = FrmViewNew.listvar;
                        break;
                        
                    case "Reason":
                        if (SW.SWGridCheckReapted(GrdReason, FrmViewNew.listvar, 0))
                        {
                            GrdReason.Rows.Add();
                            RowCount = GrdReason.RowCount;
                            GrdReason.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdReason.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                            GrdReason.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdReason.CurrentCell = GrdReason.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists",SW.strCompanyName);
                        }
                        break;

                    case "RejReason":
                        if (SW.SWGridCheckReapted(GrdRej, FrmViewNew.listvar, 0))
                        {
                            GrdRej.Rows.Add();
                            RowCount = GrdRej.RowCount;
                            GrdRej.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdRej.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                            GrdRej.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRej.CurrentCell = GrdRej.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                        }
                        break;

                    case "RewReason":
                        if (SW.SWGridCheckReapted(GrdRw, FrmViewNew.listvar, 0))
                        {
                            GrdRw.Rows.Add();
                            RowCount = GrdRw.RowCount;
                            GrdRw.Rows[RowCount - 2].Cells[0].Value = FrmViewNew.listvar;
                            GrdRw.Rows[RowCount - 2].Cells[1].Value = FrmViewNew.ListSubVar;
                            GrdRw.Rows[RowCount - 2].Cells[2].Selected = true;
                            GrdRw.CurrentCell = GrdRw.Rows[RowCount - 2].Cells[2];
                        }
                        else
                        {
                            MessageBox.Show("Reason Already Exists", SW.strCompanyName);
                        }
                        break;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FillSubAssembly(string JobcardNo)
        {
            GrdJobcard.Rows.Clear();
            DataTable DT = new DataTable();
            DT = BL.PrdEntrySelect("FillSubAssem", JobcardNo,"","","","","");
            if (DT.Rows.Count > 0)
            {
                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    GrdJobcard.Rows.Add();
                    GrdJobcard.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                    GrdJobcard.Rows[i].Cells[1].Value = DT.Rows[i]["ItemCode"].ToString();
                    GrdJobcard.Rows[i].Cells[2].Value = DT.Rows[i]["ItemName"].ToString();
                    GrdJobcard.Rows[i].Cells[3].Value = "Finished";
                    GrdJobcard.Rows[i].Cells[20].Value = "NO";
                }
            }
        }

        public void DisplayDtTable(String Type ,String ProductionNo)
        {
            try
            {
                Type="SelectMachine";                
                DataTable dt = new DataTable();
                dt = BL.PrdEntrySelect(Type, ProductionNo,"","","","","");
                if (dt.Rows.Count > 0)
                {
                   GrdPrd.Rows.Clear();
                   int i = 0; 
                    while(i < dt.Rows.Count)
                    {
                       // GrdPrd.Rows.Add();
                        GrdPrd.Rows[i].Cells[0].Value = dt.Rows[i]["MachineCode"].ToString();
                        GrdPrd.Rows[i].Cells[1].Value = dt.Rows[i]["MachineName"].ToString();
                        GrdPrd.Rows[i].Cells[3].Value = dt.Rows[i]["Remarks"].ToString();
                        i += 1;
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

        public void DisplayStock(String Type, String ProductionNo)
        {
            try
            {
                Type = "SelectStock";              
                DataTable dt = new DataTable();
                dt = BL.PrdEntrySelect(Type, ProductionNo,"","","","","");
                if (dt.Rows.Count > 0)
                {
                    GrdPart.Rows.Clear();
                    int i = 0;
                    while (i < dt.Rows.Count)
                    {
                        GrdPart.Rows.Add();
                        GrdPart.Rows[i].Cells[0].Value = dt.Rows[i]["JobCardNo"].ToString();
                        GrdPart.Rows[i].Cells[1].Value = dt.Rows[i]["PartNo"].ToString();
                        GrdPart.Rows[i].Cells[2].Value = dt.Rows[i]["PartName"].ToString();
                        GrdPart.Rows[i].Cells[3].Value = dt.Rows[i]["MachineCode"].ToString();
                        GrdPart.Rows[i].Cells[4].Value = dt.Rows[i]["MachineName"].ToString();
                        GrdPart.Rows[i].Cells[5].Value = dt.Rows[i]["RetItemCode"].ToString();
                        GrdPart.Rows[i].Cells[6].Value = dt.Rows[i]["RetItemName"].ToString();
                        GrdPart.Rows[i].Cells[8].Value = dt.Rows[i]["PrdQty"].ToString();
                        GrdPart.Rows[i].Cells[9].Value = dt.Rows[i]["AcceptQty"].ToString();
                        GrdPart.Rows[i].Cells[10].Value = dt.Rows[i]["ReworkQty"].ToString();
                        GrdPart.Rows[i].Cells[11].Value = dt.Rows[i]["RejectQty"].ToString();
                        GrdPart.Rows[i].Cells[12].Value = dt.Rows[i]["Remarks"].ToString();
                        GrdPart.Rows[i].Cells[7].Value = dt.Rows[i]["StockQty"].ToString();
                        GrdPart.Rows[i].Cells[13].Value = dt.Rows[i]["ScrapWeight"].ToString();
                        GrdPart.Rows[i].Cells[14].Value = dt.Rows[i]["ScrapCode"].ToString(); 
                        i += 1;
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

        public void DisplayJobcard(String Type,String ProductionNo)
        {
            try
            {
                String com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
                DtData1 = BL.PrdEntrySelect(Type,ProductionNo,"","","","","");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DisplayIdle(String Type, String ProductionNo)
        {
            try
            {
                DtData2 = BL.PrdEntrySelect(Type, ProductionNo,"","","","","");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DisplayRew(String Type, String ProductionNo)
        {
            try
            {
                DtData4 = BL.PrdEntrySelect(Type, ProductionNo,"","","","","");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DisplayRej(String Type, String ProductionNo)
        {
            try
            {
                DtData5 = BL.PrdEntrySelect(Type, ProductionNo,"","","","","");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        public void DisplayBin(String Type, String ProductionNo)
        {
            try
            {
                DtData6 = BL.PrdEntrySelect(Type, ProductionNo, "", "", "", "", "");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayTool(String Type, String ProductionNo)
        {
            try
            {
                DtData7 = BL.PrdEntrySelect(Type, ProductionNo, "", "", "", "", "");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(String Type, String ProductionNo)
        {
            try
            {               
                DataTable dt = new DataTable();
                dt = BL.PrdEntrySelect("SelectHd", ProductionNo,"","","","","");
                if (dt.Rows.Count > 0)
                {                    
                    int i = 0;
                    while (i <= dt.Rows.Count - 1)
                    {
                        if (Convert.ToString(dt.Rows[i]["ProductionDate"]) == "")
                        {
                            TxtEntryDt.Text = "";
                        }
                        else
                        {
                            TxtEntryDt.Text = (Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy"));
                        }
                        CmbShift.Text = dt.Rows[i]["Shift"].ToString();
                        TxtRemark.Text = dt.Rows[i]["Remarks"].ToString();
                        CmbProdType.Text = dt.Rows[i]["ProductType"].ToString();
                        Cmbjobcardtype.Text = dt.Rows[i]["JobcardType"].ToString();

                        i += 1;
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
      
        private void GrdJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdJobcard, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                    {
                        if (Cmbjobcardtype.Text != "")
                        {

                            if (GrdJobcard.RowCount == 1)
                            {
                                if (Cmbjobcardtype.Text == "General")
                                {
                                    Callsearch("JobCard");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                    FrmV.Show(this);
                                }
                            }

                            
                        }
                        else
                        {

                            MessageBox.Show("Select the Jobcard Type", SW.strCompanyName);
                            return;
                        }

                    }

                   if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                    {
                        if (Cmbjobcardtype.Text != "")
                        {
                            if (Cmbjobcardtype.Text == "Branch")
                            {
                                Callsearch("JobCardOut");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                FrmV.Show(this);
                            }
                            else if (Cmbjobcardtype.Text == "Rework")
                            {
                                Callsearch("JobCardRework");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Jobcard Type", SW.strCompanyName);
                        }
                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 4)
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            if(Cmbjobcardtype.Text=="General")
                            {
                            Callsearch("ReturnCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                            }
                            else
                            {
                            Callsearch("RetitemBranch");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                            }
                        }
                    }
                    else if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Operator");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                        }
                    }
                    else if (GrdJobcard.CurrentCell.ColumnIndex == 8)
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("Tool");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                        }
                    }

                    else if (GrdJobcard.CurrentCell.ColumnIndex == 21)
                    {
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("LotNo");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                        }
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdPrd.Rows.Insert(GrdPrd.CurrentRow.Index, DataGrid);
                }                
                if (e.KeyCode == Keys.F2)
                {
                    SqlConnection con;
                    con = SW.SwotConnection();
                    DataSet DS = new DataSet();
                    StrSql = "Delete From Tbl_TempProd";
                    SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                    SDA.Fill(DS, "Tbl_TempProd");

                    String JobCardNo, RetItemCode, MachineCode;
                    MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    InnerDataDelF2(DtData1, MachineCode);
                    ReasonDataDelF2(DtData2, MachineCode, JobCardNo, RetItemCode);
                    RewReasonDataDelF2(DtData4, MachineCode, JobCardNo, RetItemCode);
                    RejReasonDataDelF2(DtData5, MachineCode, JobCardNo, RetItemCode);
                    ToolDataDelF2(DtData7, MachineCode, JobCardNo, RetItemCode);
                    SW.STRowDelete(GrdJobcard);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdReason, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Reason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String MachineCode, JobCardNo, RetItemCode;
                    MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    ReasonDataDelF2(DtData2, MachineCode, JobCardNo, RetItemCode);
                    SW.STRowDelete(GrdReason);
                }
                SW.SWRowHeaderNo(GrdReason);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdPart_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdPart, 0, 13);
                }
                SW.SWRowHeaderNo(GrdPart);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdPrd_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int a = Convert.ToInt16(GrdPart.SelectedRows);
                int keyCode = (int)Keys.F1;
               //Single machine only allowed next verion inculde 
                //if (e.KeyCode == Keys.Enter)
                //{
                //    e.SuppressKeyPress = true;
                //    SW.SWGridLastColRowGen(GrdPrd, 0, 13);
                //}
                //if (e.KeyCode == Keys.F2)
                //{
                //    String MachineCode;
                //    MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                //    InnerDataDelF2(DtData1, MachineCode);
                //    ReasonDataDelF2Out(DtData2, MachineCode);
                //    RewReasonDataDelF2Out(DtData4, MachineCode);
                //    RejReasonDataDelF2Out(DtData5, MachineCode);
                //    ToolDataDelF2Out(DtData7, MachineCode);
                //    SW.STRowDelete(GrdPrd);
                //}
                //if (e.KeyCode == Keys.F3)
                //{
                //    DataGridViewRow DataGrid = new DataGridViewRow();
                //    GrdPrd.Rows.Insert(GrdPrd.CurrentRow.Index, DataGrid);
                //}
                if (GrdPrd.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                }
               

                SW.SWRowHeaderNo(GrdPrd);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {
            try
            {
                String PrdEntStMandatory = SW.SWGet_Name("PrdEntStMandatory", "Tbl_ProductionSettingScreen", "1", "1");
                if (PrdEntStMandatory == "YES")
                {
                    GrdJobcard.Tag = "SSSSSSSOODDOOONOOOOOOOOOOOOOOOOOOO";
                }
                else
                {
                    GrdJobcard.Tag = "SSSSSSSOOOOOOONOOOOOOOOOOOOOOOOOOO";
                }

                string Jobcardno, PartNo, RetCode, MachineNo;
                Double ProdQty = 0, AccQty = 0;
                
                //SqlConnection con;
                //con = SW.SwotConnection();
                //StrSql = "Delete From Tbl_TmpProdEnt";
                //DataSet DS = new DataSet();
                //SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                //SDA.Fill(DS, "Tbl_TmpProdEnt");
                //StrSql = "Delete From Tbl_TmpPrdPart";
                //DataSet DS1 = new DataSet();
                //SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql, con);
                //SDA1.Fill(DS1, "Tbl_TmpPrdPart");

                BL.PrdPartInsert("", "", "", "", 0, 0, "", "PrdProd", DtAllocate1);
                Blayer BL1 = new Blayer();
                for (int j = 0; j < GrdPrd.RowCount ; j++)
                {
                    String MacCode = Convert.ToString(GrdPrd.Rows[j].Cells[0].Value);
                    for (int i = 0; i < DtData1.Rows.Count; i++)
                    {
                        if (MacCode == Convert.ToString(DtData1.Rows[i]["MachineCode"]))
                        {
                            MachineNo = Convert.ToString(DtData1.Rows[i]["MachineCode"]);
                            Jobcardno = Convert.ToString(DtData1.Rows[i]["JobCardNo"]);
                            PartNo = Convert.ToString(DtData1.Rows[i]["PartNo"]);
                            RetCode = Convert.ToString(DtData1.Rows[i]["RetItemCode"]);
                            ProdQty = Convert.ToDouble(DtData1.Rows[i]["PrdQty"]);
                            AccQty = Convert.ToDouble(DtData1.Rows[i]["AcceptQty"]);
                            BL1.PrdPartInsert(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text, Jobcardno, PartNo, RetCode, ProdQty, AccQty, MachineNo, "BtnProcess", DtAllocate1);
                        }
                    }


                    if (Cmbjobcardtype.Text == "Rework")
                    {
                        GrdPart.Rows.Clear();
                        for (int inti = 0; inti <= DtData1.Rows.Count - 1; inti++)
                        {
                            GrdPart.Rows.Add();
                            GrdPart.Rows[inti].Cells[0].Value = DtData1.Rows[inti]["JobCardNo"].ToString();
                            GrdPart.Rows[inti].Cells[1].Value = DtData1.Rows[inti]["PartNo"].ToString();
                            GrdPart.Rows[inti].Cells[2].Value = DtData1.Rows[inti]["PartName"].ToString();
                            GrdPart.Rows[inti].Cells[3].Value = DtData1.Rows[inti]["MachineCode"].ToString();
                            GrdPart.Rows[inti].Cells[4].Value = SW.SWGet_Name("MachineName", "Tbl_MachineHd", "MachineCode", DtData1.Rows[inti]["MachineCode"].ToString());
                            GrdPart.Rows[inti].Cells[5].Value = DtData1.Rows[inti]["RetItemCode"].ToString();
                            GrdPart.Rows[inti].Cells[6].Value = DtData1.Rows[inti]["RetItemName"].ToString();
                            GrdPart.Rows[inti].Cells[8].Value = DtData1.Rows[inti]["PrdQty"].ToString();
                            GrdPart.Rows[inti].Cells[9].Value = DtData1.Rows[inti]["AcceptQty"].ToString();
                            GrdPart.Rows[inti].Cells[10].Value = DtData1.Rows[inti]["ReworkQty"].ToString();
                            GrdPart.Rows[inti].Cells[11].Value = DtData1.Rows[inti]["RejectQty"].ToString();
                            GrdPart.Rows[inti].Cells[12].Value = DtData1.Rows[inti]["Remarks"].ToString();
                            GrdPart.Rows[inti].Cells[7].Value = DtData1.Rows[inti]["PrdQty"].ToString();
                            GrdPart.Rows[inti].Cells[8].Style.BackColor = Color.Green;
                            GrdPart.Rows[inti].Cells[13].Value = DtData1.Rows[inti]["ScrapWeight"].ToString();
                            GrdPart.Rows[inti].Cells[14].Value = DtData1.Rows[inti]["ScrapCode"].ToString();
                        }

                    }
                    else
                    {
                        FillJobGrid();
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

        private void GrdPrd_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp1.Visible = true;
                }
                if (GrdPrd.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;

                if (Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value) == "")
                {
                    GrdPrd.CurrentRow.Cells[3].ReadOnly = true;
                }
                else
                {
                    GrdPrd.CurrentRow.Cells[3].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdPrd_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
                lblhelp1.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp2.Visible = true;
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 4)
                {
                    lblhelp3.Visible = true;
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                {
                    lblhelp3.Visible = true;
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 8)
                {
                    lblhelp3.Visible = true;
                }
                if (GrdJobcard.RowCount > 1)
                {
                    LblJobDelRow.Visible = true;
                }
                else
                {
                    LblJobDelRow.Visible = false;
                }

                //Caculation();
                //ChkIssueQty();

                if (GrdJobcard.CurrentCell.ColumnIndex == 14 || GrdJobcard.CurrentCell.ColumnIndex == 15 || GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 19)
                {
                    Double PrdQty, AccQty, RewQty, RejQty, BalQty;


                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        BalQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[13].Value);
                        PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);

                        if (PrdQty > BalQty)
                        {
                            MessageBox.Show("Produced Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[14].Value = "0.00";
                            return;
                        }

                        if (PrdQty < AccQty)
                        {
                            MessageBox.Show("Accepted Quantity should not be greater then Producted Quantity", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[15].Value = "0.00";
                            GrdJobcard.Rows[i].Cells[16].Value = "0.00";
                            GrdJobcard.Rows[i].Cells[18].Value = "0.00";
                            return;
                        }
                        else
                        {
                            RejQty = Convert.ToDouble(PrdQty - (AccQty + RewQty));
                            GrdJobcard.Rows[i].Cells[18].Value = Convert.ToDouble(RejQty);
                        }
                        Double Scrapweight;
                        if (PrdQty > 0)
                        {
                            Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                            if (Scrapweight > 0)
                            {
                                GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value).ToString()));
                            }
                        }
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 19)
                {
                    Double PrdQty, AccQty, RewQty, RejQty;

                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                        if (PrdQty < AccQty + RewQty)
                        {
                            MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[16].Value = "0.00";
                            GrdJobcard.Rows[i].Cells[18].Value = "0.00";
                            return;
                        }
                        else
                        {
                            Double Rej_Qty;
                            Rej_Qty = PrdQty - (AccQty + RewQty);
                            GrdJobcard.Rows[i].Cells[18].Value = Rej_Qty.ToString();
                        }
                        Double Scrapweight;
                        if (PrdQty > 0)
                        {
                            Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                            if (Scrapweight > 0)
                            {
                                GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value).ToString()));
                            }
                        }
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 20 || GrdJobcard.CurrentCell.ColumnIndex == 21)
                {
                    Double PrdQty, AccQty, RewQty, RejQty;

                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                        if (PrdQty < AccQty + RewQty + RejQty)
                        {
                            MessageBox.Show("Rejected Quantity wrong entry", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[17].Value = PrdQty - (AccQty + RewQty);
                            return;
                        }
                        else
                        {
                            Double Rew_Qty;
                            Rew_Qty = PrdQty - (AccQty + RejQty);
                            GrdJobcard.Rows[i].Cells[16].Value = Rew_Qty.ToString();
                        }
                        Double Scrapweight;
                        if (PrdQty > 0)
                        {
                            Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                            if (Scrapweight > 0)
                            {
                                GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value).ToString()));
                            }
                        }
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 10 || GrdJobcard.CurrentCell.ColumnIndex == 11)
                {
                    //DateTime STime, ETime;

                    //Double ShiftType = Convert.ToDouble(SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                    //for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    //{

                    //    if (Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value) != "")
                    //    {
                    //        STime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                    //        ETime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                    //        if (ShiftType == 0)
                    //        {
                    //            if (ETime < STime)
                    //            {
                    //                MessageBox.Show("EndTime should not be Less than Start Time", SW.strCompanyName);
                    //                GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                    //                return;
                    //            }
                    //        }

                    //        else if (string.IsNullOrEmpty(Convert.ToString(ShiftType)))
                    //        {
                    //            if (ETime < STime)
                    //            {
                    //                MessageBox.Show("EndTime should not be Less than Start Time", SW.strCompanyName);
                    //                GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                    //                return;
                    //            }
                    //        }
                    //        else
                    //        {
                    //        }

                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }



        private void TimeCalculation1()
        {
            for (int i = 1; i <= 1; i++)
            {
                if (GrdJobcard.Rows[0].Cells[9].Value == "")
                {
                    GrdJobcard.Rows[0].Cells[9].Value = "00:00:00";
                }
                if (GrdJobcard.Rows[0].Cells[10].Value == "")
                {
                    GrdJobcard.Rows[0].Cells[10].Value = "00:00:00";
                }
                if (GrdJobcard.Rows[0].Cells[11].Value == "")
                {
                    GrdJobcard.Rows[0].Cells[11].Value = "00:00:00";
                }
                try
                {
                    GrdJobcard.Rows[0].Cells[9].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[9].Value)).ToString("HH:mm:ss");
                }
                catch (Exception ex)
                {
                    GrdJobcard.Rows[0].Cells[9].Value = "00:00:00";
                    //MessageBox.Show(ex.Message.ToString());
                    return;
                }
                try
                {
                    GrdJobcard.Rows[0].Cells[10].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[10].Value)).ToString("HH:mm:ss");
                }
                catch (Exception ex)
                {
                    GrdJobcard.Rows[0].Cells[10].Value = "00:00:00";
                    //MessageBox.Show(ex.Message.ToString());
                    return;
                }
                try
                {
                    GrdJobcard.Rows[0].Cells[11].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[11].Value)).ToString("HH:mm:ss");
                }
                catch (Exception ex)
                {
                    GrdJobcard.Rows[i].Cells[11].Value = "00:00:00";
                    // MessageBox.Show(ex.Message.ToString());
                    return;
                }
                DateTime STime, ETime, IdleTime, diffTime, prdTime, CycleTimeNew;
                TimeSpan TS, prdtimes;
                double TotalCycleTm = 0, TotalProductionHo = 0, ExcpetedQty = 0, CTSh = 0, CTSm = 0, CTSs = 0;
                Double ShiftType = Convert.ToDouble(SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                String Reitemcode = Convert.ToString(GrdJobcard.Rows[0].Cells[4].Value);
                string CycleTime = SW.SWGet_Name("CycleTime", "Tbl_flowprocessdt", "RetItemCode", Reitemcode);
                if (CycleTime != "")
                {

                    string sp = CycleTime;
                    string[] no = sp.Split(':');
                    Double CTS = Convert.ToDouble(no[0]);
                    Double CTS1 = Convert.ToDouble(no[1]);
                    Double CTS2 = Convert.ToDouble(no[2]);

                    CTSh = (CTS) * 3600;
                    CTSm = CTS1 * 60;
                    CTSs = CTS2;
                    TotalCycleTm = CTSh + CTSm + CTSs;
                }
                STime = Convert.ToDateTime(GrdJobcard.Rows[0].Cells[9].Value);
                ETime = Convert.ToDateTime(GrdJobcard.Rows[0].Cells[10].Value);
                IdleTime = Convert.ToDateTime(GrdJobcard.Rows[0].Cells[11].Value);
                TS = ETime - STime;
                int TSH = (TS.Hours * 3600);
                int TSM = (TS.Minutes * 60);
                int TSS = TS.Seconds;
                TotalProductionHo = TSH + TSM + TSS;
                if (TotalCycleTm > 0)
                {
                    ExcpetedQty = Math.Round((TotalProductionHo / TotalCycleTm), 2);
                }
                else
                {
                    ExcpetedQty = 0.00;
                }
                if (CmbShift.Text != "Night Shift" || ShiftType == 1)
                {
                    if (ShiftType == 0 && GrdJobcard.Rows[0].Cells[10].Value.ToString() != "00:00:00" && STime < ETime)
                    {

                        TS = ETime - STime;
                        GrdJobcard.Rows[0].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                        GrdJobcard.Rows[0].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[25].Value)).ToString("HH:mm:ss");
                        prdTime = Convert.ToDateTime(GrdJobcard.Rows[0].Cells[25].Value);
                        TS = prdTime - IdleTime;
                        GrdJobcard.Rows[0].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");

                        GrdJobcard.Rows[0].Cells[26].Value = TS.Hours;
                        GrdJobcard.Rows[0].Cells[27].Value = TS.Minutes;
                        GrdJobcard.Rows[0].Cells[33].Value = ExcpetedQty;

                    }
                    else
                    {
                        ETime = ETime.AddDays(1);
                        TS = ETime - STime;
                        GrdJobcard.Rows[0].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                        GrdJobcard.Rows[0].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[25].Value)).ToString("HH:mm:ss");
                        prdTime = Convert.ToDateTime(GrdJobcard.Rows[0].Cells[25].Value);
                        TS = prdTime - IdleTime;
                        GrdJobcard.Rows[0].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");

                        GrdJobcard.Rows[0].Cells[26].Value = TS.Hours.ToString("00");
                        GrdJobcard.Rows[0].Cells[27].Value = TS.Minutes.ToString("00");
                        GrdJobcard.Rows[0].Cells[33].Value = ExcpetedQty;

                    }
                }
                else
                {
                    ETime = ETime.AddDays(1);
                    TS = ETime - STime;
                    GrdJobcard.Rows[0].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                    GrdJobcard.Rows[0].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[25].Value)).ToString("HH:mm:ss");
                    prdTime = Convert.ToDateTime(GrdJobcard.Rows[0].Cells[25].Value);
                    TS = prdTime - IdleTime;
                    GrdJobcard.Rows[0].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");

                    GrdJobcard.Rows[0].Cells[26].Value = TS.Hours.ToString("00");
                    GrdJobcard.Rows[0].Cells[27].Value = TS.Minutes.ToString("00");
                    GrdJobcard.Rows[0].Cells[33].Value = ExcpetedQty;

                }

                String STime11 = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[9].Value)).ToString("HH:mm:ss");
                String ETime11 = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[0].Cells[10].Value)).ToString("HH:mm:ss");
                DateTime STime1 = Convert.ToDateTime(STime11);
                DateTime ETime1 = Convert.ToDateTime(ETime11);

                DataTable Dt1 = new DataTable();
                Dt1 = BL.PrdEntrySelect("CheckShiftHours", "", "", "", CmbShift.Text, TxtMachino.Text, TxtEntryDt.Text);
                int Row1 = Dt1.Rows.Count;
                if (Dt1.Rows.Count > 0)
                {
                    DateTime ShiftSthr, ShiftEndHr;
                    String ShiftSthr1, ShiftEndHr1;
                    ShiftSthr1 = Convert.ToDateTime(Convert.ToDateTime(Dt1.Rows[0]["StartTime"])).ToString("HH:mm:ss");
                    ShiftEndHr1 = Convert.ToDateTime(Convert.ToDateTime(Dt1.Rows[0]["EndTime"])).ToString("HH:mm:ss");
                    ShiftSthr = Convert.ToDateTime(ShiftSthr1);
                    ShiftEndHr = Convert.ToDateTime(ShiftEndHr1);
                    if (ShiftType == 1)
                    {
                        if (STime1 < ShiftSthr || ETime1 > ShiftEndHr)
                        {
                            MessageBox.Show("SHIFT HOURS IS MISMATCHING", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {

                    }

                }

            }

        }
        
         

        private void TimeCalculation()
        {
            for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
            {
                if (GrdJobcard.Rows[i].Cells[9].Value =="")
                {
                   GrdJobcard.Rows[i].Cells[9].Value = "00:00:00";
                }
                if (GrdJobcard.Rows[i].Cells[10].Value == "")
                {
                    GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                }
                if (GrdJobcard.Rows[i].Cells[11].Value == "")
                {
                    GrdJobcard.Rows[i].Cells[11].Value = "00:00:00";
                }
                try
                {
                    GrdJobcard.Rows[i].Cells[9].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value)).ToString("HH:mm:ss");
                }
                catch (Exception ex)
                {
                    GrdJobcard.Rows[i].Cells[9].Value = "00:00:00";
                    //MessageBox.Show(ex.Message.ToString());
                    return;
                }
                try
                {
                    GrdJobcard.Rows[i].Cells[10].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value)).ToString("HH:mm:ss");
                }
                catch (Exception ex)
                {
                    GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                    //MessageBox.Show(ex.Message.ToString());
                    return;
                }
                try
                {
                    GrdJobcard.Rows[i].Cells[11].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[11].Value)).ToString("HH:mm:ss");
                }
                catch (Exception ex)
                {
                    GrdJobcard.Rows[i].Cells[11].Value = "00:00:00";
                   // MessageBox.Show(ex.Message.ToString());
                    return;
                }
                DateTime STime, ETime, IdleTime, diffTime,prdTime, CycleTimeNew;
                TimeSpan TS, prdtimes;
                double TotalCycleTm = 0, TotalProductionHo = 0, ExcpetedQty = 0, CTSh = 0, CTSm = 0, CTSs=0;
                    Double ShiftType = Convert.ToDouble(SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                   String Reitemcode = Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value);
                   string CycleTime = SW.SWGet_Name("CycleTime", "Tbl_flowprocessdt", "RetItemCode", Reitemcode);
                   if (CycleTime != "")
                   {
                    
                          string sp =CycleTime;
                       string[] no = sp.Split(':');
                       Double CTS = Convert.ToDouble(no[0]);
                       Double CTS1 = Convert.ToDouble(no[1]);
                       Double CTS2 = Convert.ToDouble(no[2]);
                       //CTS = CycleTimeNew;
                        CTSh = (CTS) * 3600;
                        CTSm = CTS1 * 60;
                        CTSs = CTS2;
                       TotalCycleTm = CTSh + CTSm + CTSs;
                   }
                        STime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                        ETime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                        IdleTime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[11].Value);
                        TS = ETime - STime;
                        int TSH = (TS.Hours * 3600);
                        int TSM = (TS.Minutes * 60);
                        int TSS = TS.Seconds;
                        TotalProductionHo = TSH + TSM + TSS;
                        if (TotalCycleTm > 0)
                        {
                            ExcpetedQty = Math.Round((TotalProductionHo / TotalCycleTm), 2);
                        }
                        else
                        {
                            ExcpetedQty = 0.00;
                        }
                        if (CmbShift.Text != "Night Shift" || ShiftType == 1)
                        {
                            if (ShiftType == 0 && GrdJobcard.Rows[i].Cells[10].Value.ToString() != "00:00:00" && STime < ETime)
                            {
                                //ETime = ETime.AddDays(1);
                                TS = ETime - STime;
                                GrdJobcard.Rows[i].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                                GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value)).ToString("HH:mm:ss");
                                prdTime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value);
                                TS = prdTime - IdleTime;
                                GrdJobcard.Rows[i].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                                //GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value)).ToString("HH:mm:ss");
                                GrdJobcard.Rows[i].Cells[26].Value = TS.Hours;
                                GrdJobcard.Rows[i].Cells[27].Value = TS.Minutes;
                                GrdJobcard.Rows[i].Cells[33].Value = ExcpetedQty;

                                //int cc = Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value).Length;

                                //  DateTime startDate = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                                // DateTime endDate = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                                // double IdleHours = Convert.ToDouble(GrdJobcard.Rows[i].Cells[11].Value);
                                //double ProdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                                // IdleHours = 0.00;
                                // TimeSpan difference = endDate.Subtract(startDate);
                                //double minutes = difference.TotalHours;
                                //double dd = Math.Ceiling((double)minutes - IdleHours);
                                //GrdJobcard.Rows[i].Cells[25].Value = dd.ToString();
                                //double c = (ProdQty / dd);
                                //GrdJobcard.Rows[i].Cells[26].Value = c.ToString();
                                //double f = (c * 60);
                                //GrdJobcard.Rows[i].Cells[27].Value = f.ToString();
                            }
                            else
                            {
                                ETime = ETime.AddDays(1);
                                TS = ETime - STime;
                                GrdJobcard.Rows[i].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                                GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value)).ToString("HH:mm:ss");
                                prdTime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value);
                                TS = prdTime - IdleTime;
                                GrdJobcard.Rows[i].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                                //GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value)).ToString("HH:mm:ss");
                                GrdJobcard.Rows[i].Cells[26].Value = TS.Hours.ToString("00");
                                GrdJobcard.Rows[i].Cells[27].Value = TS.Minutes.ToString("00");
                                GrdJobcard.Rows[i].Cells[33].Value = ExcpetedQty;

                            }
                        }
                        else
                        {
                            ETime = ETime.AddDays(1);
                            TS = ETime - STime;
                            GrdJobcard.Rows[i].Cells[25].Value = TS.Hours.ToString("00") +":" + TS.Minutes.ToString("00") +":" + TS.Seconds.ToString("00") ;
                            GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value)).ToString("HH:mm:ss");
                            prdTime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value);
                            TS = prdTime - IdleTime;
                            GrdJobcard.Rows[i].Cells[25].Value = TS.Hours.ToString("00") + ":" + TS.Minutes.ToString("00") + ":" + TS.Seconds.ToString("00");
                            //GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[25].Value)).ToString("HH:mm:ss");
                            GrdJobcard.Rows[i].Cells[26].Value = TS.Hours.ToString("00");
                            GrdJobcard.Rows[i].Cells[27].Value = TS.Minutes.ToString("00");
                            GrdJobcard.Rows[i].Cells[33].Value = ExcpetedQty;

                        }
                        //else
                        //{
                        //    //ETime = ETime.AddDays(1);
                        //    TS = STime - ETime;
                        //    //GrdJobcard.Rows[i].Cells[11].Value = TS.ToString().Substring(0, 5);

                        //    //int aa = Convert.ToString(GrdJobcard.Rows[i].Cells[9].Value).Length;
                        //    //int bb = Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value).Length;
                        //    DateTime DT1 = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                        //    DateTime DT2 = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                        //    DT2 = DT2.AddDays(1);
                        //    TS = DT2 - DT1;
                        //    GrdJobcard.Rows[i].Cells[25].Value = TS;
                        //    GrdJobcard.Rows[i].Cells[26].Value = TS.Hours;
                        //    GrdJobcard.Rows[i].Cells[27].Value = TS.Minutes;
                           
                        //}
                        String STime11 = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value)).ToString("HH:mm:ss");
                        String ETime11 = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value)).ToString("HH:mm:ss");
                        DateTime STime1 = Convert.ToDateTime(STime11);
                        DateTime ETime1 = Convert.ToDateTime(ETime11);

                       //DateTime Esmtimeinsert = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[11].Value);
                        DataTable Dt1 = new DataTable();
                        Dt1 = BL.PrdEntrySelect("CheckShiftHours", "", "", "", CmbShift.Text, TxtMachino.Text, TxtEntryDt.Text);
                        int Row1 = Dt1.Rows.Count;
                        if (Dt1.Rows.Count > 0)
                        {
                            DateTime ShiftSthr, ShiftEndHr;
                            String ShiftSthr1, ShiftEndHr1;
                           ShiftSthr1= Convert.ToDateTime(Convert.ToDateTime(Dt1.Rows[0]["StartTime"])).ToString("HH:mm:ss");
                           ShiftEndHr1 = Convert.ToDateTime(Convert.ToDateTime(Dt1.Rows[0]["EndTime"])).ToString("HH:mm:ss");
                           ShiftSthr = Convert.ToDateTime(ShiftSthr1);
                           ShiftEndHr = Convert.ToDateTime(ShiftEndHr1);
                           if (ShiftType == 1)
                           {
                               if (STime1 < ShiftSthr || ETime1 > ShiftEndHr)
                               {
                                   MessageBox.Show("SHIFT HOURS IS MISMATCHING", SW.strCompanyName);
                                   return;
                               }
                           }
                           else
                           {
                               //if (STime1 < ShiftSthr || STime1 > ShiftEndHr || ETime1 > ShiftEndHr)
                               //{
                               //    MessageBox.Show("SHIFT HOURS IS MISMATCHING", SW.strCompanyName);
                               //    return;
                               //}
                           }

                        }
                
            }

        }
       

        private void GrdJobcard_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //Caculation();
                //ChkIssueQty();
                if (GrdJobcard.CurrentCell.ColumnIndex == 11)
                {
                    String prd, prd1, prd2;// = "0";
                    //String prd1 = "0";
                    //String prd2 = "0";
                    double OT = 0.00;
                    double OT1 = 0.00;
                    double OT2 = 0.00;
                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        if (Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value) != null && Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value) != "")
                        {
                            prd = Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value);
                        }
                        else
                        {
                            prd = "00:00:00";
                        }
                        string[] sps;
                        sps = prd.Split(":".ToCharArray());
                        prd = sps[0];
                        prd1 = sps[1];
                        prd2 = sps[2];
                        OT = int.Parse(prd);
                        OT1 = int.Parse(prd1);
                        OT2 = int.Parse(prd2);
                        if (Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value) != null && Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value) != "")
                        {
                            if (OT < 0 || OT1 < 0 || OT2 < 0)
                            {
                                MessageBox.Show("Idle Hours Should Not be Greater Than Production Hours");
                                return;


                            }

                        }
                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 14 || GrdJobcard.CurrentCell.ColumnIndex == 15 || GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18)
                    {
                        Double PrdQty, AccQty, RewQty, RejQty, BalQty;
                        for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                        {
                            BalQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[13].Value);
                            PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                            AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                            RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                            RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);


                            if (PrdQty > BalQty)
                            {
                                MessageBox.Show("Produced Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[14].Value = "0.00";
                                return;
                            }

                            if (PrdQty < AccQty)
                            {
                                MessageBox.Show("Accepted Quantity should not be greater then Producted Quantity", SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[15].Value = "0.00";
                                GrdJobcard.Rows[i].Cells[16].Value = "0.00";
                                GrdJobcard.Rows[i].Cells[18].Value = "0.00";
                                return;
                            }
                            else
                            {
                                RejQty = Convert.ToDouble(PrdQty - (AccQty + RewQty));
                                GrdJobcard.Rows[i].Cells[18].Value = Convert.ToDouble(RejQty);
                            }
                            Double Scrapweight;
                            if (PrdQty > 0)
                            {
                                Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                                if (Scrapweight > 0)
                                {
                                    GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                    GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value).ToString()));
                                }
                            }
                        }
                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 15 || GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 19)
                    {
                        Double PrdQty, AccQty, RewQty, RejQty;
                        for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                        {
                            PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                            AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                            RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                            RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                            if (PrdQty < AccQty + RewQty)
                            {
                                MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[16].Value = "0.00";
                                GrdJobcard.Rows[i].Cells[18].Value = "0.00";
                                return;
                            }
                            else
                            {
                                Double Rej_Qty;
                                Rej_Qty = PrdQty - (AccQty + RewQty);
                                GrdJobcard.Rows[i].Cells[18].Value = Rej_Qty.ToString();
                            }
                            Double Scrapweight;
                            if (PrdQty > 0)
                            {
                                Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                                if (Scrapweight > 0)
                                {
                                    GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                    GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value).ToString()));
                                }
                            }
                        }
                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 19)
                    {
                        Double PrdQty, AccQty, RewQty, RejQty;
                        for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                        {
                            PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                            AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                            RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                            RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                            if (PrdQty < AccQty + RewQty + RejQty)
                            {
                                MessageBox.Show("Rejected Quantity wrong entry", SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[18].Value = PrdQty - (AccQty + RewQty);
                            }
                            else
                            {
                                Double Rew_Qty;
                                Rew_Qty = PrdQty - (AccQty + RejQty);
                                GrdJobcard.Rows[i].Cells[16].Value = Rew_Qty.ToString();
                            }
                            Double Scrapweight;
                            if (PrdQty > 0)
                            {
                                Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                                if (Scrapweight > 0)
                                {
                                    GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                    GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value).ToString()));
                                }
                            }
                        }
                    }

                    //if (GrdJobcard.CurrentCell.ColumnIndex == 9 || GrdJobcard.CurrentCell.ColumnIndex == 10)
                    //{
                    //    DateTime STime, ETime,IdleTime;
                    //        TimeSpan TS;



                    //    Double ShiftType = Convert.ToDouble(SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                    //    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    //    {

                    //        if (Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value) != "")
                    //        {
                    //            try
                    //            {
                    //                GrdJobcard.Rows[i].Cells[9].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value)).ToString("HH:mm:ss");                                 
                    //            }
                    //            catch (Exception ex)
                    //            {
                    //                GrdJobcard.Rows[i].Cells[9].Value = "00:00:00";
                    //               // MessageBox.Show(ex.Message.ToString());
                    //                return;
                    //            }
                    //            try
                    //            {
                    //                GrdJobcard.Rows[i].Cells[10].Value = Convert.ToDateTime(Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value)).ToString("HH:mm:ss");
                    //            }
                    //            catch (Exception ex)
                    //            {
                    //                GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                    //                //MessageBox.Show(ex.Message.ToString());
                    //                return;
                    //            }

                    //            STime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                    //            ETime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                    //            if (ShiftType == 0)
                    //            {
                    //                //ETime = ETime.AddDays(1);
                    //                TS = ETime - STime;
                    //               GrdJobcard.Rows[i].Cells[25].Value=Convert.ToDateTime(TS.ToString()).ToString("HH:mm:ss");

                    //                if (ETime < STime)
                    //                {
                    //                    MessageBox.Show("EndTime should not be Less than Start Time", SW.strCompanyName);
                    //                    GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                    //                    return;
                    //                }
                    //            }

                    //            else if (string.IsNullOrEmpty(Convert.ToString(ShiftType)))
                    //            {
                    //                //ETime = ETime.AddDays(1);
                    //                TS = ETime - STime;
                    //                GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(TS.ToString()).ToString("HH:mm:ss"); 
                    //                if (ETime < STime)
                    //                {
                    //                    MessageBox.Show("EndTime should not be Less than Start Time", SW.strCompanyName);
                    //                    GrdJobcard.Rows[i].Cells[10].Value = "00:00:00";
                    //                    return;
                    //                }
                    //            }
                    //            else 
                    //            {
                    //                STime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                    //                ETime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);

                    //               // ETime = ETime.AddDays(1);
                    //                TS = ETime - STime;

                    //                GrdJobcard.Rows[i].Cells[25].Value = Convert.ToDateTime(TS.ToString()).ToString("HH:mm:ss"); ;
                    //            }

                    //        }
                    //    }
                    //}
                    //TimeCalculation();

                    if (GrdJobcard.CurrentCell.ColumnIndex == 6)
                    {
                        SqlConnection con;
                        con = SW.SwotConnection();
                        StrSql = "Delete From Tbl_TempProd";
                        DataSet DS = new DataSet();
                        SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                        SDA.Fill(DS, "Tbl_TempProd");
                        DataTable DtInsert = new DataTable();
                    }
                    lblhelp2.Visible = false;
                    lblhelp3.Visible = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReason.CurrentCell.ColumnIndex == 0)
                {
                    lblhelp4.Visible = true;
                }
                if (GrdReason.RowCount > 1)
                {
                    LblReDelRow.Visible = true;
                }
                else
                {
                    LblReDelRow.Visible = false;
                }

                if (Convert.ToString(GrdReason.CurrentRow.Cells[0].Value) == "")
                {
                    GrdReason.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdReason.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReason.RowCount > 1)
                {
                    LblReDelRow.Visible = true;
                }
                else
                {
                    LblReDelRow.Visible = false;
                }
                lblhelp4.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
      
        private void SubTotal()
        {
            try
            {
                Double dPrdtot, dAcctot, dRwtot, dRejtot;
                dPrdtot = 0.0; dAcctot = 0.0; dRwtot = 0.0; dRejtot = 0.0;

                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    dAcctot = dAcctot + Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                    dRwtot = dRwtot + Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                    dRejtot = dRejtot + Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                    dPrdtot = dAcctot + dRwtot + dRejtot;
                }
                TxtAccQty.Text = dAcctot.ToString();
                TxtReworkQty.Text = dRwtot.ToString();
                TxtRejQty.Text = dRejtot.ToString();
                TxtPrdQty.Text = dPrdtot.ToString();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FillJobGrid()
        {
            DataTable DTPart = new DataTable();
            DataTable DtDataStk = new DataTable();
            SqlConnection SqlCon;
            double ActQty = 0, ExpQty = 0, SAQty = 0,  RetPndQty = 0.000;;
            string SubJobCardno, SlNoStatus;
            int Count = 0;

            SqlCon = SW.SwotConnection();
            SqlCon.Open();
            StrSql = "Select a.* from Tbl_TmpPrdPart a,Tbl_FlowProcessDt b  where a.PartNo=b.ItemCode and a.RetItemCode=b.RetItemCode Order By a.PartNo,b.OpNo";
            SqlCommand cmd = new SqlCommand(StrSql, SqlCon);
            SqlDataReader dr = cmd.ExecuteReader();
            DTPart.Load(dr);
            dr.Close();
            SqlCon.Close();
            try
            {
                Double StkQty = 0.0000, NeedQty = 0, PrevOPNo = 0, Norms = 0.0000, OldQty = 0, ProdQty = 0;
                Double OPno = 0, RTStk = 0, SubStk = 0, BomRevisionNo = 0, SlNoStk = 0, PProdQty = 0;
                string FlowRevisionNo = "0";
                String RCode;

                GrdPart.Rows.Clear();
                int inti = 0;
                int intj = 0;
                intj = DTPart.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    GrdPart.Rows.Add();
                    GrdPart.Rows[intr].Cells[0].Value = DTPart.Rows[inti]["JobCardNo"].ToString();
                    GrdPart.Rows[intr].Cells[1].Value = DTPart.Rows[inti]["PartNo"].ToString();
                    GrdPart.Rows[intr].Cells[2].Value = DTPart.Rows[inti]["PartName"].ToString();
                    GrdPart.Rows[intr].Cells[3].Value = DTPart.Rows[inti]["MachineCode"].ToString();
                    GrdPart.Rows[intr].Cells[4].Value = SW.SWGet_Name("MachineName", "Tbl_MachineHd", "MachineCode", DTPart.Rows[inti]["MachineCode"].ToString());
                    GrdPart.Rows[intr].Cells[5].Value = DTPart.Rows[inti]["RetItemCode"].ToString();
                    GrdPart.Rows[intr].Cells[6].Value = DTPart.Rows[inti]["RetItemName"].ToString();
                    GrdPart.Rows[intr].Cells[8].Value = DTPart.Rows[inti]["PrdQty"].ToString();
                    GrdPart.Rows[intr].Cells[9].Value = DTPart.Rows[inti]["AcceptQty"].ToString();
                    GrdPart.Rows[intr].Cells[10].Value = DTPart.Rows[inti]["ReworkQty"].ToString();
                    GrdPart.Rows[intr].Cells[11].Value = DTPart.Rows[inti]["RejectQty"].ToString();
                    GrdPart.Rows[intr].Cells[12].Value = DTPart.Rows[inti]["Remarks"].ToString();
                    GrdPart.Rows[inti].Cells[13].Value = DTPart.Rows[inti]["ScrapWeight"].ToString();
                    GrdPart.Rows[inti].Cells[14].Value = DTPart.Rows[inti]["ScrapCode"].ToString();
                    //GrdPart.Rows[inti].Cells[31].Value = DTPart.Rows[inti]["Temperature"].ToString();
                    FlowRevisionNo = Convert.ToString(SW.SWGet_Name("ProcessRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));
                    
                    GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(SW.SWGetTblFld("IssueQty", "Tbl_ItemIssueStock", "JobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString(), "ItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "", ""));
                    String PartNo = SW.SWGet_NameTwo("ItemCode", "Tbl_FlowProcessRev", "RetItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "revno", FlowRevisionNo);
                    OPno = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessRev", "ItemCode", PartNo, "RetItemCode", DTPart.Rows[inti]["RetItemCode"].ToString(), "revno", FlowRevisionNo));
                    String OpCode = SW.SWGetTblFld("OpCode", "Tbl_FlowProcessRev", "ItemCode", PartNo, "RetItemCode", DTPart.Rows[inti]["RetItemCode"].ToString(), "Revno", FlowRevisionNo);

                    if (OPno == 10) /// Live
                    {
                        if (Cmbjobcardtype.Text == "General")
                        {
                            SqlConnection con;
                            DataTable DtDataBom = new DataTable();
                            DataTable DtDataSubBom = new DataTable();
                            DataTable DtDataAlterMat= new DataTable();
                            if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "OpCode", OpCode) == false)
                            {
                                DtDataBom = BL.PrdEntryBomSelect("SubAssembly", DTPart.Rows[inti]["PartNo"].ToString(), OpCode,"");
                            }
                            else
                            {
                                string JobType = SW.SWGet_Name("Flag", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString());
                                if (JobType.ToString() == "Main")
                                {
                                    DtDataBom = BL.PrdEntryBomSelect("JobInitiationMain", DTPart.Rows[inti]["PartNo"].ToString(), DTPart.Rows[inti]["JobCardNo"].ToString(),"");
                                }
                                else if (JobType.ToString() == "Sub")
                                {
                                    DtDataBom = BL.PrdEntryBomSelect("JobInitiationSub", DTPart.Rows[inti]["PartNo"].ToString(), DTPart.Rows[inti]["JobCardNo"].ToString(),"");
                                }
                                else
                                {
                                    MessageBox.Show("JobCard Type Issues");
                                    return;
                                }
                            }

                            BomRevisionNo = Convert.ToDouble(SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));
                            Double s = 0;
                            Count = 0;
                            SW.SWExecuteQuery("Delete from  Tbl_AssMinQty");

                            for (int i = 0; i < DtDataBom.Rows.Count; i++)
                            {
                                 
                                
                                String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                                String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);

                                string JobCardNo = DTPart.Rows[inti]["JobCardNo"].ToString();
                                ProdQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());
                                PProdQty = 0;
                                DtDataAlterMat = BL.PrdEntryBomSelect("AlternativeMaterial", FgCode, JobCardNo,BMatCode);
                                for (int N = 0; N < DtDataAlterMat.Rows.Count; N++)
                                {
                                    ProdQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());
                                    ProdQty = ProdQty - PProdQty;
                                    DtDataStk.Rows.Clear();
                                    DtDataStk = BL.PrdEntryStkChk("ChkIssueStock", TxtLocationCode.Text, "", JobCardNo, FgCode, DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "");
                                    if (DtDataStk.Rows.Count > 0)
                                    {
                                        if (DtDataStk.Rows[0]["Qty"] == DBNull.Value || DtDataStk.Rows[0]["Qty"].ToString() == "")
                                        {
                                            StkQty = 0;
                                        }
                                        else
                                        {
                                            StkQty = Convert.ToDouble(DtDataStk.Rows[0]["Qty"]);
                                        }
                                    }


                                    DtDataSubBom.Rows.Clear();
                                    SAQty = 0; SubStk = 0;
                                    DtDataSubBom = BL.PrdEntryStkChk("ChkSA", TxtLocationCode.Text, "", DTPart.Rows[inti]["JobCardNo"].ToString(), FgCode, DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "");
                                    if (DtDataSubBom.Rows.Count > 0)
                                    {

                                        if (SW.ChkRecordsTwo("viwJobcard", "ParentJobCard", DTPart.Rows[inti]["JobCardNo"].ToString(), "SubItemCode", BMatCode) > 0)
                                        {
                                            SubJobCardno = SW.SWGet_NameTwo("SubAssJobCardNo", "ViwJobCard", "SubItemCode", DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "ParentJobCard", DTPart.Rows[inti]["JobCardNo"].ToString());
                                        }
                                        else
                                        {
                                            SubJobCardno = SW.SWGet_NameTwo("SubAssJobCardNo", "ViwJobCard", "SubItemCode", DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "JobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString());
                                        }
                                        SAQty = Convert.ToDouble(DtDataSubBom.Rows[0]["BOMQty"]);


                                        SubStk = 0;
                                        DtDataSubBom.Rows.Clear();
                                        string SubAssmlyIssue = SW.SWGet_Name("SubAssmlyIssue", "Tbl_StoresSettingScreen", "SubAssmlyIssue", "Yes");
                                        if (SubAssmlyIssue == "Yes")
                                        {
                                            DtDataSubBom = BL.PrdEntryStkChk("SubStockSubAss", TxtLocationCode.Text, JobCardNo, SubJobCardno, FgCode, DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "");
                                        }
                                        else
                                        {
                                            DtDataSubBom = BL.PrdEntryStkChk("SubStock", TxtLocationCode.Text, JobCardNo, SubJobCardno, FgCode, DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "");
                                        }
                                        if (DtDataSubBom.Rows.Count > 0)
                                        {

                                            if (DtDataSubBom.Rows[0]["Quantity"] == DBNull.Value || DtDataSubBom.Rows[0]["Quantity"].ToString() == "")
                                            {
                                                SubStk = 0;
                                            }
                                            else
                                            {
                                                SubStk = Convert.ToDouble(DtDataSubBom.Rows[0]["Quantity"]);
                                            }
                                        }

                                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "RevNo", BomRevisionNo.ToString()));
                                        if (Norms == 0)
                                        {
                                            Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BOMAlternateRev", "PartCode", FgCode, "AlterMaterialCode", DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "RevNo", BomRevisionNo.ToString()));
                                        }

                                        ExpQty = ProdQty * Norms;

                                    }
                                    else
                                    {


                                        Norms = 0;
                                        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "RevNo", BomRevisionNo.ToString()));
                                        if (Norms == 0)
                                        {
                                            Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BOMAlternateRev", "PartCode", FgCode, "AlterMaterialCode", DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString(), "RevNo", BomRevisionNo.ToString()));
                                        }

                                        if (Norms == 0)
                                        {
                                            MessageBox.Show("This Item :" + BMatCode + " :Check BOM", SW.strCompanyName);
                                            return;
                                        }
                                        ExpQty = ProdQty * Norms;
                                    }

                                    con = SW.SwotConnection();
                                    con.Open();
                                    StrSql = "Select  PrdQty from Tbl_PrdEntJob where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and PartNo='" + DTPart.Rows[inti]["PartNo"].ToString() + "' and ProductionNo='" + TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text + "'";
                                    cmd = new SqlCommand(StrSql, con);
                                    dr = cmd.ExecuteReader();

                                    if (dr.Read())
                                    {
                                        if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                                        {
                                            OldQty = 0;
                                        }
                                        else
                                        {
                                            OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                                            OldQty = OldQty * Norms;
                                        }
                                    }
                                    dr.Close();
                                    con.Close();
                                    s = Convert.ToDouble(SW.SWGet_NameThree("NCPB", "ViewBomAlternateItemRMSUBDC ", "PartCode", Convert.ToString(FgCode), "AlterMaterialCode", Convert.ToString(DtDataAlterMat.Rows[N]["AlterMaterialcode"].ToString()), "revno", Convert.ToString(BomRevisionNo)));
                                    // s = Convert.ToDouble(SW.SWGet_NameTwo  ("NCPB", "ViewBomAlternateItemRMSUBDC ", "PartCode", Convert.ToString(FgCode), "MaterialCode", Convert.ToString(BMatCode)));
                                    if (s == 0)
                                    {
                                        s = 1;
                                    }
                                    ActQty = (StkQty + SubStk) / (Norms / s);
                                    // if (ActQty > ProdQty) ActQty = ProdQty;
                                    //SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty)values('" + DTPart.Rows[inti]["JobCardNo"].ToString() + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(StkQty / (Norms / s), 6) + "," + SW.STRndFormatNo((StkQty + SubStk), 6) + " )");
                                    if (Count == 0)
                                    {
                                        //    if (SW.STRndFormatNo((ProdQty) * (Norms / s), 6) > SW.STRndFormatNo(Convert.ToDouble((Convert.ToDouble(StkQty) * s) + SubStk + OldQty), 6))
                                        //    {
                                        //        PProdQty = PProdQty + ActQty;                                           
                                        //    }  
                                        PProdQty = PProdQty + SW.STRndFormatNo(ActQty, 3);
                                    }
                                }
                                ProdQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());
                                double ss = SW.STRndFormatNo(StkQty / (Norms / s), 6);
                                if (Double.IsNaN(ss) || Double.IsInfinity(ss))
                                {
                                    ss = 0;
                                }
                                SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty)values('" + DTPart.Rows[inti]["JobCardNo"].ToString() + "'," + (PProdQty) + ",'" + BMatCode + "','" + FgCode + "'," + ss + "," + SW.STRndFormatNo((StkQty + SubStk), 6) + " )");
                                if (SW.STRndFormatNo(ProdQty,3)> SW.STRndFormatNo(PProdQty,3))
                                {
                                    GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                                    GrdPart.Rows[intr].Cells[9].Value = "0.0"; GrdPart.Rows[intr].Cells[10].Value = "0.0"; GrdPart.Rows[intr].Cells[11].Value = "0.0";
                                    Count = 1;
                                }
                                else
                                {
                                    GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Green;
                                }
                            }


                            if (Count == 1)
                            {
                                GrpPopup.Visible = true;
                                GrpPopup.BringToFront();
                                DataTable DtPopup = new DataTable();
                                DtPopup = BL.PrdEntryStkChk("PopupNew", TxtLocationCode.Text, "", "", "", "", "");
                                GridPopup.DataSource = DtPopup;
                                SW.SWRowHeaderNocomp(GridPopup);
                                GridPopup.AutoSizeCols();
                            }
                            //s = Convert.ToDouble(SW.SWGet_NameTwo("NCPB", "Tbl_BomDt", "PartCode", Convert.ToString(FgCode), "MaterialCode", Convert.ToString(BMatCode)));
                            //if (s == 0)
                            //{
                            //    s = 1;
                            //}
                            con = SW.SwotConnection();
                            con.Open();
                            //StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' Group by JobCardNo,FgCode ";
                            StrSql = "Select JobCardNo,FgCode, floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' Group by JobCardNo,FgCode ";
                            cmd = new SqlCommand(StrSql, con);
                            dr = cmd.ExecuteReader();
                            RetPndQty = Convert.ToDouble(SW.SWGet_NameTwo("Qty", "ViwJobCardProdPndNew", "jobcardno", Convert.ToString(GrdPart.Rows[intr].Cells[0].Value), "Retitemcode", Convert.ToString(GrdPart.Rows[intr].Cells[5].Value)));
                            if (dr.Read())
                            {
                                if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                                {
                                    GrdPart.Rows[intr].Cells[7].Value = "0";
                                }
                                else
                                {
                                    if (Convert.ToDouble(dr["MinQty"]) > RetPndQty)
                                    {
                                        GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(RetPndQty).ToString();
                                    }
                                    else
                                    {
                                        GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(dr["MinQty"].ToString());
                                    }
                                   

                                }
                            }
                            dr.Close();
                            con.Close();
                            SW.SWExecuteQuery("Delete from  Tbl_AssMinQty");

                            if (Convert.ToDouble(GrdPart.Rows[intr].Cells[8].Value) > Convert.ToDouble(GrdPart.Rows[intr].Cells[7].Value))
                            {
                                GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                                GrdPart.Rows[intr].Cells[9].Value = "0.0"; GrdPart.Rows[intr].Cells[10].Value = "0.0"; GrdPart.Rows[intr].Cells[11].Value = "0.0";
                            }
                        }
                        else
                        {
                            SqlConnection con;
                            DataTable DtDataBom = new DataTable();
                            DataTable DtDataSubBom = new DataTable();

                            DtDataBom = BL.PrdEntryBomSelect("BranchItems", DTPart.Rows[inti]["PartNo"].ToString(), DTPart.Rows[inti]["JobCardNo"].ToString(),"");

                            BomRevisionNo = Convert.ToDouble(SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));

                            Count = 0;
                            SW.SWExecuteQuery("Delete from  Tbl_AssMinQty");

                            for (int i = 0; i < DtDataBom.Rows.Count; i++)
                            {
                                String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                                String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);
                                string JobCardNo = DTPart.Rows[inti]["JobCardNo"].ToString();
                                string Flag = SW.SWGetTblFld("Flag", "ViwJobCard", "SubAssJobCardNo", JobCardNo, "", "", "", "");
                                con = SW.SwotConnection();
                                con.Open();

                                if (SW.ChkRepeatDataThree("ViwJobCard", "JobCardNo", JobCardNo, "SubItemCode", BMatCode, "SAQty", "0") == false)
                                {
                                    String SubAssJobCardNo = SW.SWGetTblFld("SubAssJobCardNo", "ViwJobCard", "JobCardNo", JobCardNo, "SubItemCode", BMatCode, "Flag", "Sub");
                                    StrSql = "Select Quantity as Qty from Tbl_PartStock where JobCardNo='" + SubAssJobCardNo + "' and ItemCode='" + BMatCode + "' and LocationCode='" + TxtLocationCode.Text + "'";
                                }
                                else
                                {
                                    StrSql = "Select Sum(IssueQty) Qty from Tbl_ItemIssueStock where JobCardNo='" + JobCardNo + "' and FgItemCode='" + FgCode + "' and ItemCode='" + BMatCode + "' and LocationCode='" + TxtLocationCode.Text + "'";
                                }

                                cmd = new SqlCommand(StrSql, con);
                                dr = cmd.ExecuteReader();
                                StkQty = 0;
                                if (dr.Read())
                                {
                                    if (dr["Qty"] == DBNull.Value || dr["Qty"].ToString() == "")
                                    {
                                        StkQty = 0;
                                    }
                                    else
                                    {
                                        StkQty = Convert.ToDouble(dr["Qty"].ToString());
                                    }
                                }

                                dr.Close();
                                con.Close();

                                ProdQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());

                                Norms = 0;
                                Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", BMatCode, "RevNo", BomRevisionNo.ToString()));

                                if (Norms == 0)
                                {
                                    MessageBox.Show("This Item :" + BMatCode + " :Check BOM", SW.strCompanyName);
                                    return;
                                }
                                ExpQty = ProdQty * Norms;


                                con.Open();
                                StrSql = "Select  PrdQty from Tbl_PrdEntJob where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and PartNo='" + DTPart.Rows[inti]["PartNo"].ToString() + "' and ProductionNo='" + TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text + "'";
                                cmd = new SqlCommand(StrSql, con);
                                dr = cmd.ExecuteReader();

                                if (dr.Read())
                                {
                                    if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                                    {
                                        OldQty = 0;
                                    }
                                    else
                                    {
                                        OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                                        OldQty = OldQty * Norms;
                                    }
                                }
                                dr.Close();
                                con.Close();

                                ActQty = (StkQty + SubStk) / Norms;
                                SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty)values('" + DTPart.Rows[inti]["JobCardNo"].ToString() + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 6) + "," + SW.STRndFormatNo((StkQty + SubStk), 6) + " )");
                                if (Count == 0)
                                {

                                    if (SW.STRndFormatNo(ExpQty, 6) > SW.STRndFormatNo((Convert.ToDouble(StkQty + SubStk + OldQty)), 6))
                                    {
                                        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                                        GrdPart.Rows[intr].Cells[9].Value = "0.0"; GrdPart.Rows[intr].Cells[10].Value = "0.0"; GrdPart.Rows[intr].Cells[11].Value = "0.0";
                                        Count = 1;
                                    }
                                    else
                                    {
                                        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Green;
                                    }
                                }
                            }

                            con = SW.SwotConnection();
                            con.Open();
                            StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' Group by JobCardNo,FgCode ";
                            cmd = new SqlCommand(StrSql, con);
                            dr = cmd.ExecuteReader();
                            

                            RetPndQty = Convert.ToDouble(SW.SWGet_NameTwo("Qty", "ViwJobCardProdPndNew", "jobcardno", Convert.ToString(GrdPart.Rows[intr].Cells[0].Value), "Retitemcode", Convert.ToString( GrdPart.Rows[intr].Cells[5].Value)));
                           
                            if (dr.Read())
                            {
                                if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                                {
                                    GrdPart.Rows[intr].Cells[7].Value = "0";
                                }
                                else
                                {
                                    if (Convert.ToDouble(dr["MinQty"]) > RetPndQty)
                                    {
                                        GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(RetPndQty).ToString();
                                    }
                                    else
                                    {
                                        GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(dr["MinQty"].ToString());
                                    }

                                }
                            }
                            dr.Close();
                            con.Close();
                            SW.SWExecuteQuery("Delete from  Tbl_AssMinQty");

                            if (Convert.ToDouble(GrdPart.Rows[intr].Cells[8].Value) > Convert.ToDouble(GrdPart.Rows[intr].Cells[7].Value))
                            {
                                GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                                GrdPart.Rows[intr].Cells[9].Value = "0.0"; GrdPart.Rows[intr].Cells[10].Value = "0.0"; GrdPart.Rows[intr].Cells[11].Value = "0.0";
                            }
                        }
                    }

                    else
                    {
                        if (Cmbjobcardtype.Text == "General")
                        {
                            PrevOPNo = OPno - 10;
                            String PartCode = SW.SWGet_NameTwo("ItemCode", "Tbl_FlowProcessrev", "RetItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "REvno", FlowRevisionNo);
                            RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessrev", "ItemCode", PartCode, "OpNo", Convert.ToString(PrevOPNo), "REvno", FlowRevisionNo));
                            //string partcode=
                           // String NCPB = SW.SWGet_Name("NCPB", "Tbl_FlowProcessDt", "RetItemCode", DTPart.Rows[inti]["RetItemCode"].ToString());
                            BomRevisionNo = Convert.ToDouble(SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));
                            FlowRevisionNo = Convert.ToString(SW.SWGet_Name("ProcessRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));
                             
                            int IPStatus = Convert.ToInt16(SW.SWGetTblFld("InProcessInspection", "Tbl_FlowProcessrev", "ItemCode", PartCode, "RetItemCode", RCode, "RevNO", FlowRevisionNo));
                            if (IPStatus == 0)
                            {
                                RTStk = Convert.ToDouble(SW.SWGetTblFld("AccQty", "Tbl_TmpProdEnt", "JobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString(), "RetItemCode", RCode, "", ""));
                            }

                            SqlConnection con1 = SW.SwotConnection();
                            con1.Open();

        
                string MaterialCode = SW.SWGet_Name("MaterialCode", "Tbl_FlowProcessAssem", "RETITEMCODE", Convert.ToString(GrdPart.CurrentRow.Cells[5].Value));

                if (MaterialCode != "")
                {
                    //string count = SW.ChkRepeatData("Tbl_FlowProcessAssem", "RETITEMCODE", Convert.ToString(GrdPart.CurrentRow.Cells[5].Value));

                    //SqlCon = SW.SwotConnection();
                    //SqlCon.Open();

                    //StrSql = "select count(MaterialCode),MaterialCode from Tbl_FlowProcessAssem where retitemcode= '" + DTPart.Rows[inti]["Retitemcode"].ToString() + "' group by MaterialCode";

                    //SqlCommand cmd1 = new SqlCommand(StrSql, SqlCon);
                    //SqlDataReader dr1 = cmd1.ExecuteReader();
                    //DTPart.Load(dr1);
                    //dr1.Close();
                    //SqlCon.Close();

                    //int inti1 = 0;
                    //int intj1 = 0;
                    //intj1 = DTPart.Rows.Count;
                    //int intr1 = 0;
                    //intr1 = 0;
                    //for (inti1 = 0; inti1 <= intj1 - 1; inti1++)
                    //{
                    //    if (dr1["materialcode"] == DBNull.Value || dr1["materialcode"].ToString() == "")
                    //    {
                    //         MessageBox.Show("qty should not empty");
                    //         return;
                    //    }
                    //}

                    DataTable dt = new DataTable();
                    dt = BL.PrdEntrySelect("checkqty", Convert.ToString(GrdPart.CurrentRow.Cells[5].Value), "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {

                        int i = 0;
                        while (i < dt.Rows.Count)
                        {
                            string materialcode = SW.SWGet_NameTwo("itemcode", "partitemissuestock", "JobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString(), "ItemCode", dt.Rows[i]["materialcode"].ToString());


                            if (materialcode == "")
                            {
                                GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                        
                                return;
                            }
                            else
                            {

                                SqlCon = SW.SwotConnection();


                                SqlCon.Open();



                                //StrSql = "Select JobCardNo, Floor(min(Qty)) as MinQty from partitemissuestock  a inner join Tbl_FlowProcessAssem b on a.itemcode=b.MaterialCode where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and b.RetItemCode='" + Convert.ToString(GrdPart.CurrentRow.Cells[5].Value) + "' Group by JobCardNo ";
                                StrSql = "SELECT '" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' AS JobCardNo, " +
           "FLOOR(ISNULL(MIN(isnull(Qty,0)),0)) AS MinQty  " +
           "FROM FlowItems a " +
           "LEFT JOIN ( " +
           "   SELECT b.MaterialCode, a.Qty, a.JobCardNo, c.WorkCenterCode, b.RetItemCode " +
           "   FROM PartItemIssueStock a " +
           "   INNER JOIN Tbl_FlowProcessAssem b ON a.ItemCode = b.MaterialCode " +
           "   INNER JOIN Tbl_FlowProcessDt c ON c.ItemCode = b.ItemCode " +
           "       AND b.RetItemCode = c.RetItemCode " +
           "       AND a.LocationCode = c.WorkCenterCode " +
           "   WHERE b.RetItemCode = '" + Convert.ToString(GrdPart.CurrentRow.Cells[5].Value) + "' " +
           "   AND a.JobCardNo = '" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' " +
           ") b ON a.RetItemCode = b.RetItemCode " +
           "    AND a.MaterialCode = b.MaterialCode " +
           "WHERE a.RetItemCode = '" + Convert.ToString(GrdPart.CurrentRow.Cells[5].Value) + "'";
                                
                                cmd = new SqlCommand(StrSql, SqlCon);
                                dr = cmd.ExecuteReader();

                                if (dr.Read())
                                {
                                    GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(dr["MinQty"]);


                                    if (Convert.ToDouble(GrdPart.Rows[intr].Cells[7].Value) < Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString()))
                                    {
                                        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                                    }

                                    else
                                    {
                                        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.LawnGreen;
                                    }
                                  
                                }
                                    dr.Close();
                                    SqlCon.Close();
                                
                       
                            }


                            i += 1;
                        }
                    }


                }

                else
                {

                    StrSql = "Select sum(Quantity) as Quantity from Tbl_PartStock where LocationCode='" + TxtLocationCode.Text + "' and JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and ItemCode='" + RCode.ToString() + "' and Quantity>=1";

                    cmd = new SqlCommand(StrSql, con1);
                    dr = cmd.ExecuteReader();
                    StkQty = 0;
                    Double StkQty1 = 0;
                    if (dr.Read())
                    {
                        if (dr["Quantity"] == DBNull.Value || dr["Quantity"].ToString() == "")
                        {
                            StkQty = 0;
                        }
                        else
                        {
                            StkQty = Convert.ToDouble(dr["Quantity"].ToString());
                            StkQty1 = Convert.ToDouble(StkQty);
                            // StkQty1 =Convert.ToDouble(StkQty) * Convert.ToDouble(NCPB);
                        }
                    }
                    dr.Close();
                    con1.Close();

                    int op = 10;
                    Double StkQty2 = 0;
                    while (op > 0)
                    {

                        string OpType = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessrev", "ItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "OpNo", Convert.ToString(PrevOPNo), "REvno", FlowRevisionNo);
                        if (OpType == "Secondary")
                        {
                            PrevOPNo = PrevOPNo - 10;

                            RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessrev", "ItemCode", PartCode, "OpNo", Convert.ToString(PrevOPNo), "REvno", FlowRevisionNo));

                            SqlConnection con2 = SW.SwotConnection();
                            con2.Open();
                            StrSql = "Select sum(Quantity) as Quantity from Tbl_PartStock where LocationCode='" + TxtLocationCode.Text + "' and JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and ItemCode='" + RCode.ToString() + "' and Quantity>=1";
                            cmd = new SqlCommand(StrSql, con2);
                            dr = cmd.ExecuteReader();
                            StkQty = 0;
                            if (dr.Read())
                            {
                                if (dr["Quantity"] == DBNull.Value || dr["Quantity"].ToString() == "")
                                {
                                    StkQty = 0;
                                }
                                else
                                {
                                    StkQty = Convert.ToDouble(dr["Quantity"].ToString());
                                    StkQty2 = Convert.ToDouble(StkQty2) + Convert.ToDouble(StkQty);
                                    // StkQty1 =Convert.ToDouble(StkQty) * Convert.ToDouble(NCPB);
                                }
                            }
                            dr.Close();
                            con2.Close();
                        }
                        else
                        {
                            op = 0;
                        }
                        op = op - 1;
                    }
                    StkQty1 = Convert.ToDouble(StkQty1) + Convert.ToDouble(StkQty2); ;
                    GrdPart.Rows[intr].Cells[7].Value = StkQty1 + RTStk;
                    NeedQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());
                    if (NeedQty > StkQty1 + RTStk + OldQty)
                    {
                        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                        GrdPart.Rows[intr].Cells[9].Value = "0.0";
                        GrdPart.Rows[intr].Cells[10].Value = "0.0";
                        GrdPart.Rows[intr].Cells[11].Value = "0.0";
                        return;
                    }
                    else
                    {
                        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Green;
                    }

                }

                            ////// > 10 Stage movement

                            //SqlConnection con;
                            //DataTable DtDataBom = new DataTable();
                            //DataTable DtDataSubBom = new DataTable();
                            //BomRevisionNo = Convert.ToDouble(SW.SWGet_Name("BomRevisionNo", "ViwJobCard", "SubAssJobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString()));
                            //if (SW.ChkRepeatDataTwoNew("Tbl_FlowProcessAssem", "ItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "OpCode", OpCode) == false)
                            //{
                            //    DtDataBom = BL.PrdEntryBomSelect("SubAssembly", DTPart.Rows[inti]["PartNo"].ToString(), OpCode,"");
                            //}

                            //for (int i = 0; i < DtDataBom.Rows.Count; i++)
                            //{
                            //    String BMatCode = Convert.ToString(DtDataBom.Rows[i]["ItemCode"]);
                            //    String FgCode = Convert.ToString(DtDataBom.Rows[i]["FgCode"]);

                            //    string JobCardNo = DTPart.Rows[inti]["JobCardNo"].ToString();
                            //    con = SW.SwotConnection();
                            //    con.Open();

                            //    StrSql = "Select Sum(IssueQty) Qty from Tbl_ItemIssueStock where LocationCode='" + TxtLocationCode.Text + "' and JobCardNo='" + JobCardNo + "' and FgItemCode='" + FgCode + "' and ItemCode='" + BMatCode + "'";
                            //    cmd = new SqlCommand(StrSql, con);
                            //    dr = cmd.ExecuteReader();
                            //    StkQty = 0;
                            //    if (dr.Read())
                            //    {
                            //        if (dr["Qty"] == DBNull.Value || dr["Qty"].ToString() == "")
                            //        {
                            //            StkQty = 0;
                            //        }
                            //        else
                            //        {
                            //            StkQty = Convert.ToDouble(dr["Qty"].ToString());
                            //        }
                            //    }

                            //    dr.Close();
                            //    con.Close();


                            //    DtDataSubBom.Rows.Clear();

                            //    SAQty = 0; SubStk = 0;
                            //    DtDataSubBom = BL.PrdEntryStkChk("ChkSA", TxtLocationCode.Text, "", DTPart.Rows[inti]["JobCardNo"].ToString(), FgCode, BMatCode, "");
                            //    if (DtDataSubBom.Rows.Count > 0)
                            //    {

                            //        if (SW.ChkRecordsTwo("viwJobcard", "ParentJobCard", DTPart.Rows[inti]["JobCardNo"].ToString(), "SubItemCode", BMatCode) > 0)
                            //        {
                            //            SubJobCardno = SW.SWGet_NameTwo("SubAssJobCardNo", "ViwJobCard", "SubItemCode", BMatCode, "ParentJobCard", DTPart.Rows[inti]["JobCardNo"].ToString());
                            //        }
                            //        else
                            //        {
                            //            SubJobCardno = SW.SWGet_NameTwo("SubAssJobCardNo", "ViwJobCard", "SubItemCode", BMatCode, "JobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString());
                            //        }
                            //        SAQty = Convert.ToDouble(DtDataSubBom.Rows[0]["BOMQty"]);


                            //        SubStk = 0;
                            //        DtDataSubBom.Rows.Clear();
                            //        DtDataSubBom = BL.PrdEntryStkChk("SubStock", TxtLocationCode.Text, "", SubJobCardno, FgCode, BMatCode, "");
                            //        if (DtDataSubBom.Rows.Count > 0)
                            //        {

                            //            if (DtDataSubBom.Rows[0]["Quantity"] == DBNull.Value || DtDataSubBom.Rows[0]["Quantity"].ToString() == "")
                            //            {
                            //                SubStk = 0;
                            //            }
                            //            else
                            //            {
                            //                SubStk = Convert.ToDouble(DtDataSubBom.Rows[0]["Quantity"]);
                            //            }
                            //        }

                            //        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", BMatCode, "RevNo", BomRevisionNo.ToString()));
                            //        ExpQty = ProdQty * Norms;

                            //    }
                            //    else
                            //    {

                            //        ProdQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());

                            //        Norms = 0;
                            //        Norms = Convert.ToDouble(SW.SWGetTblFld("Quantity", "Tbl_BomRev", "PartCode", FgCode, "MaterialCode", BMatCode, "RevNo", BomRevisionNo.ToString()));

                            //        if (Norms == 0)
                            //        {
                            //            MessageBox.Show("This Item :" + BMatCode + " :Check BOM", SW.strCompanyName);
                            //            return;
                            //        }
                            //        ExpQty = ProdQty * Norms;
                            //    }


                            //    con.Open();
                            //    StrSql = "Select  PrdQty from Tbl_PrdEntJob where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and PartNo='" + DTPart.Rows[inti]["PartNo"].ToString() + "' and ProductionNo='" + TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text + "'";
                            //    cmd = new SqlCommand(StrSql, con);
                            //    dr = cmd.ExecuteReader();

                            //    if (dr.Read())
                            //    {
                            //        if (dr["PrdQty"] == DBNull.Value || dr["PrdQty"].ToString() == "")
                            //        {
                            //            OldQty = 0;
                            //        }
                            //        else
                            //        {
                            //            OldQty = Convert.ToDouble(dr["PrdQty"].ToString());
                            //            OldQty = OldQty * Norms;
                            //        }
                            //    }
                            //    dr.Close();
                            //    con.Close();

                            //    ActQty = (StkQty + SubStk) / Norms;
                            //    SW.SWExecuteQuery("insert into Tbl_AssMinQty(JobCardNo,MinQty,ItemCode,FGCode,ExpQty,StkQty)values('" + DTPart.Rows[inti]["JobCardNo"].ToString() + "'," + (ActQty) + ",'" + BMatCode + "','" + FgCode + "'," + SW.STRndFormatNo(ExpQty, 6) + "," + SW.STRndFormatNo((StkQty + SubStk), 6) + " )");
                            //    if (Count == 0)
                            //    {

                            //        if (SW.STRndFormatNo(ExpQty, 6) > SW.STRndFormatNo((Convert.ToDouble(StkQty + SubStk + OldQty)), 6))
                            //        {
                            //            GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                            //            GrdPart.Rows[intr].Cells[9].Value = "0.0"; GrdPart.Rows[intr].Cells[10].Value = "0.0"; GrdPart.Rows[intr].Cells[11].Value = "0.0";
                            //            Count = 1;

                            //        }
                            //        else
                            //        {
                            //            GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Green;
                            //        }

                            //    }


                            //    if (Count == 1)
                            //    {
                            //        GrpPopup.Visible = true;
                            //        GrpPopup.BringToFront();
                            //        DataTable DtPopup = new DataTable();
                            //        DtPopup = BL.PrdEntryStkChk("PopupNew", TxtLocationCode.Text, "", "", "", "", "");
                            //        GridPopup.DataSource = DtPopup;
                            //        SW.SWRowHeaderNocomp(GridPopup);
                            //        GridPopup.AutoSizeCols();
                            //    }

                            //    con = SW.SwotConnection();
                            //    con.Open();
                            //    StrSql = "Select JobCardNo,FgCode, Floor(min(MinQty)) as MinQty from Tbl_AssMinQty where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' Group by JobCardNo,FgCode ";
                            //    cmd = new SqlCommand(StrSql, con);
                            //    dr = cmd.ExecuteReader();

                            //    if (dr.Read())
                            //    {
                            //        if (dr["MinQty"] == DBNull.Value || dr["MinQty"].ToString() == "")
                            //        {
                            //            GrdPart.Rows[intr].Cells[7].Value = "0";
                            //        }
                            //        else
                            //        {
                            //            GrdPart.Rows[intr].Cells[7].Value = Convert.ToDouble(dr["MinQty"].ToString());

                            //        }
                            //    }
                            //    dr.Close();
                            //    con.Close();
                            //    SW.SWExecuteQuery("Delete from  Tbl_AssMinQty");

                            //    if (Convert.ToDouble(GrdPart.Rows[intr].Cells[8].Value) > Convert.ToDouble(GrdPart.Rows[intr].Cells[7].Value))
                            //    {
                            //        GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                            //        GrdPart.Rows[intr].Cells[9].Value = "0.0"; GrdPart.Rows[intr].Cells[10].Value = "0.0"; GrdPart.Rows[intr].Cells[11].Value = "0.0";
                            //    }


                            //} //////////

                        }
                        else
                        {
                            PrevOPNo = OPno - 10;
                            String PartCode = SW.SWGet_NameTwo("ItemCode", "Tbl_FlowProcessrev", "RetItemCode", DTPart.Rows[inti]["PartNo"].ToString(), "Revno", FlowRevisionNo);
                            RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessrev", "ItemCode", PartCode, "OpNo", Convert.ToString(PrevOPNo), "Revno", FlowRevisionNo));
                            RTStk = Convert.ToDouble(SW.SWGetTblFld("AccQty", "Tbl_TmpProdEnt", "JobCardNo", DTPart.Rows[inti]["JobCardNo"].ToString(), "RetItemCode", RCode, "", ""));
                            SqlConnection con1 = SW.SwotConnection();

                            con1.Open();
                            StrSql = "Select Quantity from Tbl_PartStock where JobCardNo='" + DTPart.Rows[inti]["JobCardNo"].ToString() + "' and ItemCode='" + RCode.ToString() + "' and Quantity>=1 and LocationCode='" +TxtLocationCode.Text+"'";
                            cmd = new SqlCommand(StrSql, con1);
                            dr = cmd.ExecuteReader();
                            StkQty = 0;
                            if (dr.Read())
                            {
                                if (dr["Quantity"] == DBNull.Value || dr["Quantity"].ToString() == "")
                                {
                                    StkQty = 0;
                                }
                                else
                                {
                                    StkQty = Convert.ToDouble(dr["Quantity"].ToString());
                                }
                            }
                            dr.Close();
                            con1.Close();


                            GrdPart.Rows[intr].Cells[7].Value = StkQty + RTStk;
                            NeedQty = Convert.ToDouble(DTPart.Rows[inti]["PrdQty"].ToString());
                            if (NeedQty > StkQty + RTStk + OldQty)
                            {
                                GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Red;
                                GrdPart.Rows[intr].Cells[9].Value = "0.0";
                                GrdPart.Rows[intr].Cells[10].Value = "0.0";
                                GrdPart.Rows[intr].Cells[11].Value = "0.0";
                            }
                            else
                            {
                                GrdPart.Rows[intr].Cells[8].Style.BackColor = Color.Green;
                            }
                        }
 
                        /////////////////////


                         
                    }
                    intr += 1;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
     
        private void FrmPrdEnt_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
 
                //string IncNo = Convert.ToString(SW.SWGetMaxCode1("Tbl_PrdEntHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", TxtAccYear.Text)-1);
                //DateTime Proddate = Convert.ToDateTime(SW.SWGet_Name("productiondate", "Tbl_PrdEntHd", "IncNo", IncNo));
                //string dt1 = Convert.ToString(Convert.ToDateTime(Proddate).ToString("dd/MM/yyyy")).ToString();
                //string dt2 = Convert.ToString(Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy")).ToString();

                // string Type="DateCompare";                
                //DataTable dt = new DataTable();
                //dt = BL.PrdEntrySelect(Type, "", dt1, dt2,"", "", "");
                //if (dt.Rows.Count > 0)
                //{
                //    MessageBox.Show(dt.Rows[0]["ss"].ToString());
                //    TxtEntryDt.Text = "";
                //}
                //else
                //{
                    TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
        private void TxtEntryDt_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;
          
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWDate(keyascii, TxtEntryDt);
            //        }
            //        else
            //        {
            //            e.Handled = true;
            //        }
            //    }
            //    else
            //    {
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //} 


        }

        private void TxtEntryDt_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(lbls2, lbldate, 0);
                lbldate.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtEntryDt_Leave(object sender, EventArgs e)
        {
            try
            {
                lbldate.Visible = false;
                if (TxtEntryDt.Text.Length < 10)
                {
                    SW.IsDate(TxtEntryDt.Text);
                    TxtEntryDt.Clear();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }
      
        private void TxtEntryno_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }      
      
        private bool ChkInnerGridQty(DataTable DataTab)
        {
            String JobCardNo, RetItemCode;
            Double IdleHrs = 0, IdleDtHrs = 0, RewQty = 0, DtRewQty = 0, RejQty = 0, DtRejQty = 0;
            bool StrFlag = true;
            try
            {
                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    JobCardNo = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    RetItemCode = Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value);
                    IdleHrs = Convert.ToDouble(GrdJobcard.Rows[i].Cells[11].Value);
                    RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                    RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);                 
                   
                    StrFlag = true;
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    IdleDtHrs = 0;
                    DtRewQty = 0;
                    DtRejQty = 0;
                    int intr = 0;
                    intr = 0;
                    if (DataTab == DtData2)
                    {
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData2.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData2.Rows[inti]["RetItemCode"].ToString() == RetItemCode))
                            {
                                IdleDtHrs = IdleDtHrs + Convert.ToDouble(DataTab.Rows[inti]["IdleHours"].ToString());
                                intr += 1;
                            }
                        }
                        if (IdleHrs != IdleDtHrs)
                        {
                            MessageBox.Show("Idle Hours and Inner Grid Idle Hours Mismatch in Row No:" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                    }
                    else if (DataTab == DtData4)
                    {
                        for (inti = 0; inti <= intj-1; inti++)
                        {
                            if ((DtData4.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData4.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData4.Rows[inti]["RetItemCode"].ToString() == RetItemCode))
                            {
                                DtRewQty = DtRewQty + Convert.ToDouble(DataTab.Rows[inti]["Quantity"].ToString());
                                intr += 1;
                            }
                        }
                        if (RewQty != DtRewQty)
                        {
                            MessageBox.Show("Rework Quantity and Inner Grid Rework Quantity Mismatch in Row No:" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                    }
                    else if (DataTab == DtData5)
                    {
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData5.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData5.Rows[inti]["JobCardNo"].ToString() == JobCardNo) & (DtData5.Rows[inti]["RetItemCode"].ToString() == RetItemCode))
                            {
                                DtRejQty = DtRejQty + Convert.ToDouble(DataTab.Rows[inti]["Quantity"].ToString());
                                intr += 1;
                            }
                        }
                        if (RejQty != DtRejQty)
                        {
                            MessageBox.Show("Idle Rejected and Inner Grid Rejected Quantity Mismatch in Row No:" + (i + 1), SW.strCompanyName);
                            StrFlag = false;
                            goto End;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        End:
            return StrFlag;
        }

        private void CmbShift_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtMachiname_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtMachiname_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtMachino_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtMachino_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtPrdQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtPrdQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtAccQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtAccQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtReworkQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtReworkQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtIdle_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtIdle_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void CmbShift_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int ascii = Convert.ToInt16(e.KeyCode);
                if (ascii != 38 && ascii != 40)
                {
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdPrd_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdPrd.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdPrd_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPrd);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdPart_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdPart);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdReason);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdReason_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdReason.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("Reason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                String allow = "";
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    if (Cmbjobcardtype.Text != "")
                    {

                        if (Cmbjobcardtype.Text == "General")
                        {
                            if (GrdJobcard.RowCount == 1)
                            {

                                if (Cmbjobcardtype.Text == "General")
                                {

                                    Callsearch("JobCard");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                    FrmV.Show(this);


                                }


                            }
                            else
                            {
                                //if (GrdJobcard.RowCount > 1)
                                //{
                                //    if (GrdJobcard.CurrentCell.RowIndex != 0)
                                //    {
                                //        int RowCount = GrdJobcard.CurrentCell.RowIndex;
                                //        allow = Convert.ToString(GrdJobcard.Rows[RowCount - 1].Cells[4].Value);
                                //    }
                                //}

                                //if (allow != "" && allow != null)
                                //{
 
                                //        Callsearch("JobCard");
                                //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                //        FrmV.Show(this);
                                   

                                //}
                                //else
                                //{
                                //    MessageBox.Show("Select Before", SW.strCompanyName);

                                //}
                            }
                        }
                        else
                        {
                            if (Cmbjobcardtype.Text == "Branch")
                            {
                                Callsearch("JobCardOut");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                FrmV.Show(this);
                            }
                            else if (Cmbjobcardtype.Text == "Rework")
                            {
                                Callsearch("JobCardRework");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                FrmV.Show(this);
                            }
                        }
                    }
                    else
                    {
                        
               MessageBox.Show("Select the Jobcard Type", SW.strCompanyName);
                return;

                                
                    }
                    
                }
                else if (GrdJobcard.CurrentCell.ColumnIndex == 4)
                {
                    if (Cmbjobcardtype.Text == "General")
                    {
                        Callsearch("ReturnCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                    else if (Cmbjobcardtype.Text == "Rework")
                    {
                        Callsearch("ReworkReturnCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                    else
                    {
                        Callsearch("RetitemBranch");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                }

                //else if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                //{
                //    if (Cmbjobcardtype.Text != "")
                //    {
                //        if (Cmbjobcardtype.Text == "Branch")
                //        {
                //            Callsearch("JobCardOut");
                //            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                //            FrmV.Show(this);
                //        }
                //    }
                //    else
                //    {
                //        MessageBox.Show("Please select the Jobcard Type",SW.strCompanyName);
                //    }
                //}
                else if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                {
                    Callsearch("Operator");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
                else if (GrdJobcard.CurrentCell.ColumnIndex == 8)
                {
                    Callsearch("Tool");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }

                else if (GrdJobcard.CurrentCell.ColumnIndex == 21)
                {
                    Callsearch("LotNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                SubTotal();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtProdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtProdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtProdDate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtProdDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void TxtInnRejQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnRejQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnProdNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnProdNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnProdDate_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnProdDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnRwQty_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtInnRwQty_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RewReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.CurrentCell.ColumnIndex == 0)
                {
                    LblRewHelp.Visible = true;
                }
                if (GrdRw.RowCount > 1)
                {
                    LblRewDelRow.Visible = true;
                }
                else
                {
                    LblRewDelRow.Visible = false;
                }

                if (Convert.ToString(GrdRw.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRw.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRw.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRw.RowCount > 1)
                {
                    LblRewDelRow.Visible = true;
                }
                else
                {
                    LblRewDelRow.Visible = false;
                }
                LblRewHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRw, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RewReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String MachineCode, JobCardNo, RetItemCode;
                    MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    RewReasonDataDelF2(DtData4, MachineCode, JobCardNo, RetItemCode);
                    SW.STRowDelete(GrdRw);
                }
                SW.SWRowHeaderNo(GrdRw);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRw_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRw);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("RejReason");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.CurrentCell.ColumnIndex == 0)
                {
                    LblRejHelp.Visible = true;
                }
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }

                if (Convert.ToString(GrdRej.CurrentRow.Cells[0].Value) == "")
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = true;
                }
                else
                {
                    GrdRej.CurrentRow.Cells[2].ReadOnly = false;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdRej.RowCount > 1)
                {
                    LblRejDelRow.Visible = true;
                }
                else
                {
                    LblRejDelRow.Visible = false;
                }
                LblRejHelp.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                    SW.SWGridLastColRowGen(GrdRej, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdRej.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RejReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String MachineCode, JobCardNo, RetItemCode;
                    MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    RejReasonDataDelF2(DtData5, MachineCode, JobCardNo, RetItemCode);
                    SW.STRowDelete(GrdRej);
                }
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdRej_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRej);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnRejOk_Click(object sender, EventArgs e)
        {
            try
            {
                Double RejQty = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[18].Value);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdRej.Rows.Count - 1; i++)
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
                        count = Convert.ToDouble(GrdRej.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                }
                if (RejQty == a)
                {
                    DataTable_RejReason();
                    GrdPrd.Visible = false;
                    GrpPart.Visible = true;
                    GrpRejReason.Visible = false;
                    GrdPart.Visible = false;
                    lblhelp.Visible = false;
                    lblhelp1.Visible = false;
                    lbldate.Visible = false;
                    LblInsRow.Visible = false;
                    LblDelRow.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Rejection Quantity::" + RejQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRej.CurrentRow.Cells[2].Selected = true;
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

        private void BtnRejCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdPrd.Visible = false;
                GrpPart.Visible = true;
                GrpRejReason.Visible = false;
                GrdPart.Visible = false;
                GrpBin.Visible = false;
                GrdRej.Rows.Clear();
                lblhelp.Visible = false;
                lblhelp1.Visible = false;
                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void btnrwsave_Click(object sender, EventArgs e)
        {
            try
            {
                Double RewQty = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[16].Value);
                Double count = 0.0;
                Double a = 0.0;

                for (int i = 0; i < GrdRw.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdRw.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
                        GrdRw.Rows[i].Cells[2].Value = 0.00;
                        GrdRw.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdRw.Rows[i].Cells[2].Value);
                        a = a + count;
                    }
                }
                if (RewQty == a)
                {
                    DataTable_RewReason();
                    GrdPrd.Visible = false;
                    GrpPart.Visible = true;
                    GrpRwReason.Visible = false;
                    GrdPart.Visible = false;
                    lblhelp.Visible = false;
                    lblhelp1.Visible = false;
                    lbldate.Visible = false;
                    LblInsRow.Visible = false;
                    LblDelRow.Visible = false;
                }
                else
                {
                    MessageBox.Show("Check the Rework Quantity::" + RewQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdRw.CurrentRow.Cells[2].Selected = true;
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

        private void BtnRwCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdPrd.Visible = false;
                GrpPart.Visible = true;
                GrpRwReason.Visible = false;
                GrdPart.Visible = false;
                GrpBin.Visible = false;
                GrdRw.Rows.Clear();
                lblhelp.Visible = false;
                lblhelp1.Visible = false;
                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void ChkIssueQty()
        {
            try
            {
                String JobCardNo, PartNo, ReturnItemCode, OPCategory, PartType;
                Double ProdQty = 0, OldQty = 0, JobQty = 0;
                Double OPno = 0;

                Double StkQty = 0, NeedQty = 0, PrevOPNo = 0, Norms = 0;
                Double RTStk = 0;
                String RCode, MatCode;
                Double ExpQty;

                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    JobCardNo = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    PartNo = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                    //PartType = SW.SWGet_Name("TypeName", "Tbl_Part", "PartNo", PartNo);
                    ReturnItemCode = Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value);
                    ProdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                    OPno = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", ReturnItemCode, "", ""));
                    OPCategory = SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", ReturnItemCode, "", "");

                    if (OPno == 10)
                    {
                        SqlConnection con;
                        con = SW.SwotConnection();
                        StrSql = "Select Sum(a.IssueQty) as IssueQty from Tbl_ItemIssueStock a where a.JobCardNo='" + JobCardNo + "' and a.FGItemCode='" + PartNo + "' and a.IssueQty>0";

                        DataSet DS = new DataSet();
                        SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                        SDA.Fill(DS, "Tbl_ItemIssueStock");
                        int row = DS.Tables[0].Rows.Count;
                        int j = 0;
                        while (j < row)
                        {
                            if (DS.Tables[0].Rows[j]["IssueQty"] == DBNull.Value || DS.Tables[0].Rows[j]["IssueQty"].ToString() == "")
                            {
                                JobQty = 0;
                            }
                            else
                            {
                                JobQty = Convert.ToDouble(DS.Tables[0].Rows[j]["IssueQty"].ToString());
                            }
                            j += 1;
                        }

                        StrSql = "Select  SUM(PrdQty) as PrdQty,JobCardNo from Tbl_PrdEntJob where JobCardNo='" + JobCardNo + "' and PartNo='" + PartNo + "' and RetItemCode='" + ReturnItemCode + "' Group By JobCardNo Having SUM(PrdQty)>=1";
                        DataSet DS1 = new DataSet();
                        SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql, con);
                        SDA1.Fill(DS1, "Tbl_PrdEntJob");
                        int row1 = DS1.Tables[0].Rows.Count;
                        int k = 0;
                        while (k < row1)
                        {
                            if (DS1.Tables[0].Rows[k]["PrdQty"] == DBNull.Value || DS1.Tables[0].Rows[k]["PrdQty"].ToString() == "")
                            {
                                OldQty = 0;
                            }
                            else
                            {
                                OldQty = Convert.ToDouble(DS1.Tables[0].Rows[k]["PrdQty"].ToString());
                            }
                            k += 1;
                        }

                        Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwBomAllmaterial", "ItemCode", PartNo, "", "", "", ""));
                        Double PQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        //ExpQty = Math.Round(PQty * Norms);
                        StkQty = Math.Round(JobQty / Norms);
                        //StkQty = Math.Round(JobQty / Norms);

                        if ((StkQty) < (PQty))
                        {
                            MessageBox.Show("Available Stock Qty in Row No:" + (i + 1) + " is :" + (StkQty), SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[14].Value = 0.00;
                            return;
                        }
                    }

                    else
                    {
                        PrevOPNo = OPno - 10;
                        RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                        string RCategory = Convert.ToString(SW.SWGetTblFld("OpCategory", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", Convert.ToString(PrevOPNo), "", ""));

                        SqlConnection con7;
                        con7 = SW.SwotConnection();
                        String strsql7 = "select * from Tbl_FlowProcessDt where ItemCode='" + PartNo + "' and OpNo = (select MAX(opNo) from  Tbl_FlowProcessDt where ItemCode='" + PartNo + "' and OpCategory='Primary' and OpNo <'" + OPno + "')";
                        DataSet DS7 = new DataSet();
                        SqlDataAdapter SDA7 = new SqlDataAdapter(strsql7, con7);
                        SDA7.Fill(DS7, "Tbl_FlowProcessDt");
                        int row7 = DS7.Tables[0].Rows.Count;

                        if (row7 == 0)
                        {
                            SqlConnection con;
                            con = SW.SwotConnection();
                            StrSql = "Select Sum(a.IssueQty) as IssueQty from Tbl_ItemIssueStock a where a.JobCardNo='" + JobCardNo + "' and a.FGItemCode='" + PartNo + "' and a.IssueQty>0";
                            DataSet DS = new DataSet();
                            SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                            SDA.Fill(DS, "Tbl_ItemIssueStock");
                            int row = DS.Tables[0].Rows.Count;
                            int j = 0;
                            while (j < row)
                            {
                                if (DS.Tables[0].Rows[j]["IssueQty"] == DBNull.Value || DS.Tables[0].Rows[j]["IssueQty"].ToString() == "")
                                {
                                    JobQty = 0;
                                }
                                else
                                {
                                    JobQty = Convert.ToDouble(DS.Tables[0].Rows[j]["IssueQty"].ToString());
                                }
                                j += 1;
                            }

                            StrSql = "Select  SUM(PrdQty) as PrdQty,JobCardNo from Tbl_PrdEntJob where JobCardNo='" + JobCardNo + "' and PartNo='" + PartNo + "' and RetItemCode='" + ReturnItemCode + "' Group By JobCardNo Having SUM(PrdQty)>=1";
                            DataSet DS1 = new DataSet();
                            SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql, con);
                            SDA1.Fill(DS1, "Tbl_PrdEntJob");
                            int row1 = DS1.Tables[0].Rows.Count;
                            int k = 0;
                            while (k < row1)
                            {
                                if (DS1.Tables[0].Rows[k]["PrdQty"] == DBNull.Value || DS1.Tables[0].Rows[k]["PrdQty"].ToString() == "")
                                {
                                    OldQty = 0;
                                }
                                else
                                {
                                    OldQty = Convert.ToDouble(DS1.Tables[0].Rows[k]["PrdQty"].ToString());
                                }
                                k += 1;
                            }

                            Norms = Convert.ToDouble(SW.SWGetTblFld("Norms", "ViwBomAllmaterial", "ItemCode", PartNo, "", "", "", ""));
                            Double PQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                            StkQty = Math.Round(JobQty / Norms);

                            if ((StkQty) < (PQty))
                            {
                                MessageBox.Show("Available Stock Qty in Row No:" + (i + 1) + " is :" + (StkQty), SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[14].Value = 0.00;
                                return;
                            }
                        }
                        else
                        {
                            RCode = Convert.ToString(SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", PartNo, "OpNo", Convert.ToString(PrevOPNo), "", ""));
                            SqlConnection con;
                            con = SW.SwotConnection();
                            StrSql = "Select Sum(Quantity) Qty from Tbl_PartStock where JobCardNo='" + JobCardNo + "' and ItemCode='" + RCode + "'";
                            DataSet DS = new DataSet();
                            SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                            SDA.Fill(DS, "Tbl_PartStock");
                            int row = DS.Tables[0].Rows.Count;
                            int j = 0;
                            while (j < row)
                            {
                                if (DS.Tables[0].Rows[j]["Qty"] == DBNull.Value || DS.Tables[0].Rows[j]["Qty"].ToString() == "")
                                {
                                    JobQty = 0;
                                }
                                else
                                {
                                    JobQty = Convert.ToDouble(DS.Tables[0].Rows[j]["Qty"].ToString());
                                }
                                j += 1;
                            }

                            StrSql = "Select  SUM(PrdQty) as PrdQty,JobCardNo from Tbl_PrdEntJob where JobCardNo='" + JobCardNo + "' and PartNo='" + PartNo + "' and RetItemCode='" + ReturnItemCode + "' Group By JobCardNo Having SUM(PrdQty)>=1";
                            DataSet DS1 = new DataSet();
                            SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql, con);
                            SDA1.Fill(DS1, "Tbl_PrdEntJob");
                            int row1 = DS1.Tables[0].Rows.Count;
                            int k = 0;
                            while (k < row1)
                            {
                                if (DS1.Tables[0].Rows[k]["PrdQty"] == DBNull.Value || DS1.Tables[0].Rows[k]["PrdQty"].ToString() == "")
                                {
                                    OldQty = 0;
                                }
                                else
                                {
                                    OldQty = Convert.ToDouble(DS1.Tables[0].Rows[k]["PrdQty"].ToString());
                                }
                                k += 1;
                            }
                            if (JobQty < (ProdQty))
                            {
                                MessageBox.Show("Available Stock Qty in Row No:" + (i + 1) + " is:" + (JobQty), SW.strCompanyName);
                                GrdJobcard.Rows[i].Cells[14].Value = 0.00;
                                return;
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

        private void Caculation()
        {
            try
            {
                String JobCardNo, PartNo, ReturnItemCode;
                Double ProdQty = 0, OldQty = 0, JobQty = 0;
                Double OPno = 0;
                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    JobCardNo = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    PartNo = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                    ReturnItemCode = Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value);
                    ProdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                    OPno = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", PartNo, "RetItemCode", ReturnItemCode, "", ""));
                    SqlConnection con;
                    con = SW.SwotConnection();
                    StrSql = "Select TotalQty from Tbl_JobCard where JobCardNo='" + JobCardNo + "' and ItemCode='" + PartNo + "'";
                    DataSet DS = new DataSet();
                    SqlDataAdapter SDA = new SqlDataAdapter(StrSql, con);
                    SDA.Fill(DS, "Tbl_JobCard");
                    int row = DS.Tables[0].Rows.Count;
                    int j = 0;
                    while (j < row)
                    {
                        if (DS.Tables[0].Rows[j]["TotalQty"] == DBNull.Value || DS.Tables[0].Rows[j]["TotalQty"].ToString() == "")
                        {
                            JobQty = 0;
                        }
                        else
                        {
                            JobQty = Convert.ToDouble(DS.Tables[0].Rows[j]["TotalQty"].ToString());
                        }
                        j += 1;
                    }

                    StrSql = "Select  SUM(PrdQty) as PrdQty,JobCardNo from Tbl_PrdEntJob where JobCardNo='" + JobCardNo + "' and PartNo='" + PartNo + "' and RetItemCode='" + ReturnItemCode + "' Group By JobCardNo Having SUM(PrdQty)>=1";
                    DataSet DS1 = new DataSet();
                    SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql, con);
                    SDA1.Fill(DS1, "Tbl_JobCard");
                    int row1 = DS1.Tables[0].Rows.Count;
                    int k = 0;
                    while (k < row1)
                    {
                        if (DS1.Tables[0].Rows[k]["PrdQty"] == DBNull.Value || DS1.Tables[0].Rows[k]["PrdQty"].ToString() == "")
                        {
                            OldQty = 0;
                        }
                        else
                        {
                            OldQty = Convert.ToDouble(DS1.Tables[0].Rows[k]["PrdQty"].ToString());
                        }
                        k += 1;
                    }

                    if (JobQty < (ProdQty))
                    {
                        MessageBox.Show("Remaining Issue Qty in Row No:" + (i + 1) + " is:" + (JobQty - OldQty), SW.strCompanyName);
                        GrdJobcard.Rows[i].Cells[14].Value = 0.00;
                        return;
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

        private void FrmPrdEnt_FormClosing(object sender, FormClosingEventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Production Entry");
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
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdJobcard);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdJobcard_CellValidated(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //Caculation();
                //ChkIssueQty();
                if (GrdJobcard.CurrentCell.ColumnIndex == 11)
                {
                    String prd, prd1, prd2;
                    //TimeSpan ts;
                    //String prd = "0";
                    //String prd1 = "0";
                    //String prd2 = "0";
                    double OT = 0.00;
                    double OT1 = 0.00;
                    double OT2 = 0.00;
                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        prd = Convert.ToString(GrdJobcard.Rows[i].Cells[25].Value);
                       
                        string[] sps;
                        sps = prd.Split(":".ToCharArray());
                        prd = sps[0];
                        prd1 = sps[1];
                        prd2 = sps[2];
                        //TimeSpan ts = new TimeSpan(prd[0], prd1[1], prd[2]);
                        OT = int.Parse(prd);
                        OT1 = int.Parse(prd1);
                        OT2 = int.Parse(prd2);
                        if (OT < 0 || OT1 < 0 || OT2 < 0)
                        {
                            MessageBox.Show("Idle Hours Should Not be Greater Than Production Hours");
                            return;
                        }
                       

                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 14 || GrdJobcard.CurrentCell.ColumnIndex == 15 || GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18)
                {
                    Double PrdQty, AccQty, RewQty, RejQty,BalQty;

                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);

                        BalQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[13].Value);

                        if (PrdQty > BalQty)
                        {
                            MessageBox.Show("Produced Quantity should not be greater then Pending Quantity", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[14].Value = "0.00";
                            return;
                        }

                        if (PrdQty < AccQty)
                        {
                            MessageBox.Show("Accepted Quantity should not be greater then Producted Quantity", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[15].Value = "0.00";
                            GrdJobcard.Rows[i].Cells[16].Value = "0.00";
                            GrdJobcard.Rows[i].Cells[18].Value = "0.00";
                            return;
                        }
                        else
                        {
                            RejQty = Convert.ToDouble(PrdQty - (AccQty + RewQty));
                            GrdJobcard.Rows[i].Cells[18].Value = Convert.ToDouble(RejQty);
                        }

                        Double Scrapweight;
                        if (PrdQty > 0)
                        {
                            Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                            if (Scrapweight > 0)
                            {
                                GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value ).ToString()));
                            }
                        }
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 15 || GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 19)
                {
                    Double PrdQty, AccQty, RewQty, RejQty;

                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                        if (PrdQty < AccQty + RewQty)
                        {
                            MessageBox.Show("Rework Quantity wrong entry", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[16].Value = "0.00";
                            GrdJobcard.Rows[i].Cells[18].Value = "0.00";
                            return;
                        }

                        else
                        {
                            Double Rej_Qty;
                            Rej_Qty = PrdQty - (AccQty + RewQty);
                            GrdJobcard.Rows[i].Cells[18].Value = Rej_Qty.ToString();
                        }
                        Double Scrapweight;
                        if (PrdQty > 0)
                        {
                            Scrapweight = Convert.ToDouble(SW.SWGet_Name("Scrap", "Tbl_FlowProcessrev", "Retitemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[4].Value).ToString()));
                            if (Scrapweight > 0)
                            {
                                GrdJobcard.Rows[i].Cells[29].Value = PrdQty * Scrapweight;
                                GrdJobcard.Rows[i].Cells[30].Value = Convert.ToString(SW.SWGet_Name("ScrapCode", "Tbl_FlowProcessHd", "Itemcode", Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value ).ToString()));
                            }
                        }
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 16 || GrdJobcard.CurrentCell.ColumnIndex == 17 || GrdJobcard.CurrentCell.ColumnIndex == 18 || GrdJobcard.CurrentCell.ColumnIndex == 19)
                {
                    Double PrdQty, AccQty, RewQty, RejQty;

                    for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                    {
                        PrdQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[14].Value);
                        AccQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
                        RewQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[16].Value);
                        RejQty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[18].Value);
                        if (PrdQty < AccQty + RewQty + RejQty)
                        {
                            MessageBox.Show("Rejected Quantity wrong entry", SW.strCompanyName);
                            GrdJobcard.Rows[i].Cells[18].Value = PrdQty - (AccQty + RewQty);
                            return;
                        }

                        else
                        {
                            Double Rew_Qty;
                            Rew_Qty = PrdQty - (AccQty + RejQty);
                            GrdJobcard.Rows[i].Cells[16].Value = Rew_Qty.ToString();
                        }
                    }
                }

                if (GrdJobcard.CurrentCell.ColumnIndex == 10 || GrdJobcard.CurrentCell.ColumnIndex == 11)
                {
                   //DateTime STime, ETime;

                   // Double ShiftType = Convert.ToDouble(SW.SWGet_Name("NightShift", "Tbl_shift", "ShiftName", CmbShift.Text));
                   // for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                   // {
                       
                   //     if (Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value) != "")
                   //     {
                   //         STime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[9].Value);
                   //         ETime = Convert.ToDateTime(GrdJobcard.Rows[i].Cells[10].Value);
                   //         if (ShiftType == 0)
                   //         {
                   //             if (ETime < STime)
                   //             {
                   //                 MessageBox.Show("EndTime should not be Less than Start Time", SW.strCompanyName);
                   //                 GrdJobcard.Rows[i].Cells[10].Value = "";
                   //                 return;
                   //             }
                   //         }

                   //         else if (string.IsNullOrEmpty(Convert.ToString(ShiftType)))
                   //         {
                   //             if (ETime < STime)
                   //             {
                   //                 MessageBox.Show("EndTime should not be Less than Start Time", SW.strCompanyName);
                   //                 GrdJobcard.Rows[i].Cells[10].Value = "";
                   //                 return;
                   //             }
                   //         }
                   //         else 
                   //         {
                   //         }

                   //     }
                   //     }
                    TimeCalculation();
                     

                }
               
                lblhelp2.Visible = false;
                lblhelp3.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }     

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                Blayer BLDel = new Blayer();
                if (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 0)
                    {
                         
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        SW.SetFunctionalrights("Production", "Production Entry");
                        SW.SWFormButtonStatus(this,StrAction);
                        TxtLocationCode.Text = GrdType.CurrentRow.Cells["LocationCode"].Value.ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntryno.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayDtTable("SelectMachine", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayJobcard("SelectJobCard", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayStock("SelectStock", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayRew("SelectRew", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayIdle("SelectIdle", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayRej("SelectRej", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayBin("SelectBar", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayTool("SelectTool", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayDesaeembly("SelectDiss", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        TbCtrlProdEnt.SelectedTab = Add;
                        CmbShift.Focus();
                        CmbProdType.Enabled = false;
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {
                        
                        SW.SetFunctionalrights("Production", "Production Entry");
                        SW.SWFormButtonStatus(this, "Delete");


                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }


                        DataTable DtInc = new DataTable();
                        DataTable DtMaxInc = new DataTable();

                        //DtInc = BL.PrdEntrySelect("IncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "", "", "");
                        //DtMaxInc = BL.PrdEntrySelect("MaxIncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", SWOT_MFG.MdlAuto.StrAccYearNew, "", "");

                        //if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                        //{
                        //    string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                        //    string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                        //    if (VarInc != VarIncMax)
                        //    {
                        //        MessageBox.Show("Delete not allow", CompanyName);
                        //        return;
                        //    }
                        //}
                       
                        StrAction = "Delete";
                        String JobcardNo = SW.SWGet_Name("JobCardNo", "Tbl_PrdEntJob", "ProductionNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        if (SW.ChkReverseData("This Production No", "Tbl_InpInspHd", "ProdNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "Inprocess Inspection"))
                        {
                            if (SW.ChkReverseData("This Production No", "Tbl_PartStockTrans", "PGRNNO", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "TransFlag", "OUT", "Stock Next Level Moved"))
                            {

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    TxtLocationCode.Text = GrdType.CurrentRow.Cells["LocationCode"].Value.ToString();
                                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                                    string sp = (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                                    string[] sps;
                                    sps = sp.Split("/".ToCharArray());
                                    TxtEntryno.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                                    TxtAccYear.Text = sps[1];
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.PrdEntrySelect("Delete", sp, "", "", "", "", "");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("Deleted Successfully", SW.strCompanyName);
                                    }
                                    else
                                    {
                                        MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                    }


                                    DtData.Rows.Clear();
                                    DtData1.Rows.Clear();
                                    DtData2.Rows.Clear();
                                    DtData3.Rows.Clear();
                                    DtData4.Rows.Clear();
                                    DtData5.Rows.Clear();
                                    GrdJobcard.Rows.Clear();
                                    GrdPart.Rows.Clear();
                                    GrdReason.Rows.Clear();
                                    GrdRej.Rows.Clear();
                                    GrdRw.Rows.Clear();
                                    GrdPrd.Rows.Clear();
                                    TxtSProduct.Clear();
                                    SW.SWCntrlsClear(this);
                                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                    CodeGen();
                                    FillGrid();
                                }

                            }
                        }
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

        private void FillGrid()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.PrdEntrySelect("FillGrid", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");

                if (DTFillGrid.Rows.Count > 0)
                {
                    GrdType.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DTFillGrid;
                    GrdType.Refresh();
                }
                //int row = DTFillGrid.Rows.Count;
                //int i = 0;
                //while (i < row)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DTFillGrid.Rows[i]["ProductionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DTFillGrid.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DTFillGrid.Rows[i]["Shift"].ToString(); 
                //    GrdType.Rows[i].Cells[3].Value = DTFillGrid.Rows[i]["PartNo"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DTFillGrid.Rows[i]["PartName"].ToString();
                //    GrdType.Rows[i].Cells[7].Value = DTFillGrid.Rows[i]["LocationCode"].ToString();
                //    i += 1;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FillGrid1()
        {
            try
            {
                //  GrdType.Rows.Clear();
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.PrdEntrySelect("FillGrid1", "", TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "", "");

                if (DTFillGrid.Rows.Count > 0)
                {
                    GrdType.DataSource = DTFillGrid;
                    SW.SWRowHeaderNo(GrdType);
                }
                else
                {
                    GrdType.DataSource = DTFillGrid;
                    GrdType.Refresh();
                }


            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmPrdEnt_Activated(object sender, EventArgs e)
        {
            String Temp = "";
            Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PrdEntry", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "0";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "PrdEntry", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "0";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }


        }

        private void TxtSProduct_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                GrdType.DataSource = DT;
                //int row = DT.Rows.Count;
                //int i = 0;
                //while (i < row)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ProductionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["Shift"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["PartNo"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["PartName"].ToString();
                //    GrdType.Rows[i].Cells[5].Value = DT.Rows[i]["LocationCode"].ToString();
                //    i += 1;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdType_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdType);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSProduct_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("PrdEntry");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSProduct_Enter(object sender, EventArgs e)
        {
            try
            {
                label10.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSProduct_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("PrdEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSProduct_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PrdEntry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSProduct_Leave(object sender, EventArgs e)
        {
            try
            {
                label10.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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

                    DataTable DtInc = new DataTable();
                    DataTable DtMaxInc = new DataTable();

                    DtInc = BL.PrdEntrySelect("IncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "", "", "");
                    DtMaxInc = BL.PrdEntrySelect("MaxIncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "", "", "");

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
                    
                    
                    StrAction = "Update";
                }
                if (TxtEntryno.Text == "")
                {
                    MessageBox.Show("Rework No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEntryno.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if (SW.SWGridValidate(GrdPrd))
                        { 
                            if (SW.SWGridValidate(GrdPart))
                            {
                                    if (ChkInnerQty() == false)
                                    {
                                        return;
                                    }
 
                                        
                                    BtnProcess_Click(sender, e);        
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);                                                   
                                    }
                            }
                           
                        }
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

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Production Entry");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    DtData7.Rows.Clear();
                    DtData8.Rows.Clear();
                    GrdBin.Rows.Clear();
                    GrdTool.Rows.Clear();
                    GrdJobcard.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdReason.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    GrdDissAssem.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode .Focus();
                    FillGrid();
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    Cmbjobcardtype.SelectedIndex = 0;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtSJobcard.Clear();
                TxtSProduct.Clear();
                TxtSItem.Clear();
                TxtSItemName.Clear();
                FillGrid1();
                TxtSProduct.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void GrdPrd_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdPrd.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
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

        private void GrdJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                    {
                        if (Cmbjobcardtype.Text != "")
                        {
                            if (GrdJobcard.RowCount == 1)
                            {

                                if (Cmbjobcardtype.Text == "General")
                                {
                                    Callsearch("JobCard");
                                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                    FrmV.Show(this);
                                }
                            }

                            
                        }
                        else
                        {
                            MessageBox.Show("Please select the Jobcard Type", SW.strCompanyName);
                        }


                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                    {
                        if (Cmbjobcardtype.Text != "")
                        {
                            if (Cmbjobcardtype.Text == "Branch")
                            {
                                Callsearch("JobCardOut");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                FrmV.Show(this);
                            }
                            else if (Cmbjobcardtype.Text == "Rework")
                            {
                                Callsearch("JobCardRework");
                                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                                FrmV.Show(this);
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Jobcard Type", SW.strCompanyName);
                        }
                    }

                    if (GrdJobcard.CurrentCell.ColumnIndex == 4)
                    {
                        if (Cmbjobcardtype.Text == "General")
                        {
                            Callsearch("ReturnCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                        }
                        else if (Cmbjobcardtype.Text == "Rework")
                        {
                            Callsearch("ReworkReturnCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                        }
                        else
                        {
                            Callsearch("RetitemBranch");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.Show(this);
                        }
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

        private void GrdRw_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdRw.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("RewReason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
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

        private void GrdReason_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdReason.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Reason");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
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

        private void TbCtrlProdEnt_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlProdEnt.SelectedTab.Text == "Edit")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtData5.Rows.Clear();
                    GrdJobcard.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdReason.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Production", "Production Entry");
                    StrAction = "Save";
                   // TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                   // TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                   
                }
                if (StrAction == "Cancel")
                {
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtData5.Rows.Clear();
                    GrdJobcard.Rows.Clear();
                    GrdPart.Rows.Clear();
                    GrdReason.Rows.Clear();
                    GrdRej.Rows.Clear();
                    GrdRw.Rows.Clear();
                    GrdPrd.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FillGrid();
                    Cmbjobcardtype.SelectedIndex = 0;
                }
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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
            if (BtnSubmit.Text == "&Submit")
            {
                SW.VisibleF1Hlp(LblLocCode, lblhelp, 0);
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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
            lblhelp.Visible = false;
            CodeGen();
        }



        private bool ChkInnerQty()
        {

            bool ChkQty = true;

            DataTable DTMain = new DataTable();
            DataRow DRow1;

            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));


            for (int i = 0; i < GrdPrd.RowCount ; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ItemCode"] = Convert.ToString(GrdPrd.Rows[i].Cells[0].Value);
                DRow1["ReceivedQty"] = "0.0";
                DTMain.Rows.Add(DRow1);
            }


            DataTable DT = new DataTable();
            DT = BL.ProdEntryInnerChk("InnerChk", "", "", "", TxtLocationCode.Text, DTMain, DtData1);

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkQty = false;
                }
            }
            DTMain.Rows.Clear();
            return ChkQty;
        }

        private void CboType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbProdType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtSJobCardNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (Cmbjobcardtype.Text != "")
                {
                    if (Cmbjobcardtype.Text == "General")
                    {
                        Callsearch("JobCardTxt");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.ShowDialog(this);
                    }
                   
                }
                else
                {
                    MessageBox.Show("Please select the jobcard Type",SW.strCompanyName);
                    return;
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void txtSJobCardNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                   if (Cmbjobcardtype.Text != "")
                {
                    if (Cmbjobcardtype.Text == "General")
                    {
                        Callsearch("JobCardTxt");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.ShowDialog(this);
                    }
                    
                }
                else
                {
                    MessageBox.Show("Please select the jobcard Type",SW.strCompanyName);
                    return;
                }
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void txtSJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (Cmbjobcardtype.Text != "")
                    {
                        if (Cmbjobcardtype.Text == "General")
                        {
                            Callsearch("JobCardTxt");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                            FrmV.ShowDialog(this);
                            e.Handled = true;
                        }
                        
                    }
                    else
                    {
                        MessageBox.Show("Please select the jobcard Type", SW.strCompanyName);
                        return;
                    }
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void txtSJobCardNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //if (GrdType.Rows.Count > 0)
                //{
                //    GrdType.Rows.Clear();
                //}

                //DataTable DT = new DataTable();
                //DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                //int row = DT.Rows.Count;
                //int i = 0;
                //while (i < row)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ProductionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["Shift"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["PartNo"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["PartName"].ToString();
                //    GrdType.Rows[i].Cells[7].Value = DT.Rows[i]["LocationCode"].ToString();
                //    i += 1;
               // }


                ////DataTable DT = new DataTable();
                ////DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                ////GrdType.DataSource = DT;

               

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            TxtSJobcard.Clear();
            TxtSProduct.Clear();
            TxtSItem.Clear();
            TxtSItemName.Clear();
            FillGrid();
           // GrdType.Rows.Clear();
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
           
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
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
                        TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtTo.Focus();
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
                        TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                        TxtFrom.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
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
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        if (TxtTo.Text.Length == 10)
                        {
                            DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                            GrdType.DataSource = DT;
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
                LblSDate.Visible = false;
                if (TxtFrom.Text != "")
                {
                    if (TxtFrom.Text.Length < 10)
                    {
                        SW.IsDate(TxtFrom.Text);
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtTo.Focus();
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
                if (TxtTo.Text != "")
                {
                    if (TxtTo.Text.Length < 10)
                    {
                        SW.IsDate(TxtTo.Text);
                        TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtTo.Focus();
                    }
                    else
                    {
                        if (TxtTo.Text != "")
                        {
                            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                            {
                                TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                                TxtTo.Focus();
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
            try
            {
                DataTable DT = new DataTable();
                if (TxtFrom.Text != "")
                {
                    if (TxtTo.Text != "")
                    {
                        if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                        {
                            TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        }
                        if (TxtTo.Text.Length == 10)
                        {
                            //GrdType.Rows.Clear();
                            DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                            GrdType.DataSource = DT;
                            //int row = DT.Rows.Count;
                            //int i = 0;
                            //while (i < row)
                            //{
                            //    GrdType.Rows.Add();
                            //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ProductionNo"].ToString();
                            //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                            //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["Shift"].ToString();
                            //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["PartNo"].ToString();
                            //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["PartName"].ToString();
                            //    GrdType.Rows[i].Cells[7].Value = DT.Rows[i]["LocationCode"].ToString();
                            //    i += 1;
                            //}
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

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ProdItem");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ProdItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProdItem");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSItemName_Leave(object sender, EventArgs e)
        {

        }

        private void TxtSItemName_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //  GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                GrdType.DataSource = DT;
                //int row = DT.Rows.Count;
                //int i = 0;
                //while (i < row)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ProductionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["Shift"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["PartNo"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["PartName"].ToString();
                //    GrdType.Rows[i].Cells[7].Value = DT.Rows[i]["LocationCode"].ToString();
                //    i += 1;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void TxtSJobcard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SJobCard");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobcard_Enter(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = true;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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

        private void TxtSJobcard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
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

        private void TxtSJobcard_Leave(object sender, EventArgs e)
        {
            try
            {
                label25.Visible = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSJobcard_TextChanged(object sender, EventArgs e)
        {
            try
            {
                ////GrdType.Rows.Clear();
                DataTable DT = new DataTable();
                DT = BL.PrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
                GrdType.DataSource = DT;
                ////int row = DT.Rows.Count;
                //int i = 0;
                //while (i < row)
                //{
                //    GrdType.Rows.Add();
                //    GrdType.Rows[i].Cells[0].Value = DT.Rows[i]["ProductionNo"].ToString();
                //    GrdType.Rows[i].Cells[1].Value = Convert.ToDateTime(DT.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy");
                //    GrdType.Rows[i].Cells[2].Value = DT.Rows[i]["Shift"].ToString();
                //    GrdType.Rows[i].Cells[3].Value = DT.Rows[i]["PartNo"].ToString();
                //    GrdType.Rows[i].Cells[4].Value = DT.Rows[i]["PartName"].ToString();
                //    GrdType.Rows[i].Cells[7].Value = DT.Rows[i]["LocationCode"].ToString();
                //    i += 1;
                //}
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ChkStk_CheckedChanged(object sender, EventArgs e)
        {
            try
            {
                //return;karthi21042017
                
                if (txtSJobCardNo.Text != "" && StrAction == "Save" && ChkStk.Checked == true)
                {
                    PnlFGStock.Visible = true;
                    PnlFGStock.BringToFront();

                    GrdFGStock.Rows.Clear();
                    DataTable DT = new DataTable();
                    DT = BL.PrdEntrySelect("FGStockDetails", "", "", "", MdlAuto.StrAccYear, txtSJobCardNo.Text, "");
                    int row = DT.Rows.Count;
                    int i = 0;
                    while (i < row)
                    {
                        GrdFGStock.Rows.Add();

                        GrdFGStock.Rows[i].Cells[0].Value = DT.Rows[i]["JobCardNo"].ToString();
                        GrdFGStock.Rows[i].Cells[1].Value = DT.Rows[i]["ItemCode"].ToString();
                        GrdFGStock.Rows[i].Cells[2].Value = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", DT.Rows[i]["ItemCode"].ToString());
                        GrdFGStock.Rows[i].Cells[3].Value = DT.Rows[i]["JobCardQty"].ToString();
                        GrdFGStock.Rows[i].Cells[4].Value = DT.Rows[i]["PrdQty"].ToString();
                        GrdFGStock.Rows[i].Cells[5].Value = DT.Rows[i]["WipStk"].ToString();

                        if (DT.Rows[i]["ItemLevel"].ToString() == "1")
                        {
                            GrdFGStock.Rows[i].Cells[0].Value = " " + DT.Rows[i]["JobCardNo"].ToString();
                            GrdFGStock.Rows[i].Cells[1].Value = " " + DT.Rows[i]["ItemCode"].ToString();
                            GrdFGStock.Rows[i].DefaultCellStyle.ForeColor = Color.DarkMagenta;
                        }

                        else if (DT.Rows[i]["ItemLevel"].ToString() == "2")
                        {
                            GrdFGStock.Rows[i].Cells[0].Value = "  " + DT.Rows[i]["JobCardNo"].ToString();
                            GrdFGStock.Rows[i].Cells[1].Value = "  " + DT.Rows[i]["ItemCode"].ToString();
                            GrdFGStock.Rows[i].DefaultCellStyle.ForeColor = Color.DarkGreen;
                        }

                        else if (DT.Rows[i]["ItemLevel"].ToString() == "3")
                        {
                            GrdFGStock.Rows[i].Cells[0].Value = "   " + DT.Rows[i]["JobCardNo"].ToString();
                            GrdFGStock.Rows[i].Cells[1].Value = "   " + DT.Rows[i]["ItemCode"].ToString();
                            GrdFGStock.Rows[i].DefaultCellStyle.ForeColor = Color.DarkOliveGreen;
                        }


                        else if (DT.Rows[i]["ItemLevel"].ToString() == "4")
                        {
                            GrdFGStock.Rows[i].Cells[0].Value = "    " + DT.Rows[i]["JobCardNo"].ToString();
                            GrdFGStock.Rows[i].Cells[1].Value = "    " + DT.Rows[i]["ItemCode"].ToString();
                            GrdFGStock.Rows[i].DefaultCellStyle.ForeColor = Color.DarkOrange;
                        }

                        else if (DT.Rows[i]["ItemLevel"].ToString() == "5")
                        {
                            GrdFGStock.Rows[i].Cells[0].Value = "     " + DT.Rows[i]["JobCardNo"].ToString();
                            GrdFGStock.Rows[i].Cells[1].Value = "     " + DT.Rows[i]["ItemCode"].ToString();
                            GrdFGStock.Rows[i].DefaultCellStyle.ForeColor = Color.DarkSlateBlue;
                        }

                        i += 1;
                    }
                }
                else
                {
                    GrdFGStock.Rows.Clear();
                    PnlFGStock.Visible = false;
                    PnlFGStock.SendToBack();
                }

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnClose_Click(object sender, EventArgs e)
        {
            GrdFGStock.Rows.Clear();
            PnlFGStock.Visible = false;
            PnlFGStock.SendToBack();
        }

        private void GrdFGStock_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdFGStock);

        }

        private void BtnPopUpClose_Click(object sender, EventArgs e)
        {
            
            GrpPopup.Visible = false;
        }

        private void Cmbjobcardtype_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (Cmbjobcardtype.Text == "Branch")
            {
                CboType.Visible = false;
                CboType.SelectedIndex = -1;
                txtSJobCardNo.Clear();
                txtSJobCardNo.Visible = false;
                label22.Visible = false;
                label20.Visible = false;
            }
            else
            {
                CboType.Visible = false;
                txtSJobCardNo.Visible = false;
                label22.Visible = false;
                label20.Visible = false;
            }
        }

        private void GrdType_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdType);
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
                            TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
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
        private void GetProductionEntry()
        {
            //DataTable Dt = new DataTable();
            //Dt = BL.GetProductionEntry(Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value));
            //Max_Lot = Convert.ToInt32(Dt.Rows[0]["SINO"].ToString());
        }


        private void BtnBarcodeGenerate_Click(object sender, EventArgs e)
        {
            Int16 BinRequired = 0;
            BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
            if (BinRequired == 0)
            {
                GrdBin.Columns[0].ReadOnly = false;
                GrdBin.Columns[1].ReadOnly = false;
                return;
               
            }
            else
            {
                GrdBin.Columns[0].ReadOnly = true;
                GrdBin.Columns[1].ReadOnly = true;
            
            }

            Double b = Convert.ToDouble(SW.SWGet_NameTwo("BinQty", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
             Double a = Convert.ToDouble(TxtBinAccQty.Text);

             //Double a = Convert.ToDouble(TxtBinPrdQty.Text);
             //Max_Lot = Max_Lot + 1;
             //for (int i = 0; i < GrdBin.RowCount - 1; i++)
             //{
             //    int SINo;
             //    SINo = SW.SWGetMaxCode("Tbl_PrdEntBar", "SINO", "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value), "", "");
             //    string aa = Convert.ToString(string.Format("{0:D1}", Max_Lot));
             //   // string aaa = Convert.ToString(GrdJobcard.CurrentRow.Cells[21].Value);
             //    // string a = SW.SWDateNow().ToString("yyyy").Substring(2, 2);
             //    string BarCode;           
             //    BarCode = Convert.ToString((TxtBinLotNo.Text) + "B" + aa);
             //}
             double h = a / b;
             h = double.Parse(h.ToString().Split('.')[0]);
             double g = a % b;
             double z = 0.00;
             GrdBin.Rows.Clear();
             for (int i = 0; i < h; i++)
             {
                 GrdBin.Rows.Add();
                 GrdBin.Rows[i].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-B" + Convert.ToInt16(i + 1);
                 GrdBin.Rows[i].Cells[1].Value = Convert.ToString(b);
                 z = z + Convert.ToDouble(GrdBin.Rows[i].Cells[1].Value);
             }
             if (g > 0)
             {
                 if (GrdBin.Rows.Count != 1)
                 {
                     int v = GrdBin.Rows.Count - 1;
                     String d = Convert.ToString(GrdBin.Rows[v - 1].Cells[0].Value);
                     int f = Convert.ToInt16(d.Substring(Convert.ToString(TxtBinLotNo.Text).Length + 2));
                     GrdBin.Rows.Add();
                     GrdBin.Rows[v].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-B" + Convert.ToInt16(f + 1);
                     GrdBin.Rows[v].Cells[1].Value = Convert.ToString(g);
                     z = z + Convert.ToDouble(GrdBin.Rows[v].Cells[1].Value);
                 }
                 else
                 {
                     //GrdBin.Rows.Add();
                     //GrdBin.Rows[0].Cells[0].Value = Convert.ToString(TxtBinLotNo.Text) + "-B" + Convert.ToInt16(1);
                     //GrdBin.Rows[0].Cells[1].Value = Convert.ToString(g);
                     //z = z + Convert.ToDouble(GrdBin.Rows[0].Cells[1].Value);

                     GrdBin.Rows.Add();
                     _intIncNo = SW.SWGetMaxCode1("Tbl_PrdEntJob", "SINO", "LotNo", TxtBinLotNo.Text, "", "");
                     string s = Convert.ToString(string.Format("{0:D1}", _intIncNo));
                     string s1 = TxtBinLotNo.Text + "-B" + s;
                     GrdBin.Rows[0].Cells[0].Value = s1;
                     GrdBin.Rows[0].Cells[1].Value = Convert.ToString(g);
                     s1 = s1 + Convert.ToDouble(GrdBin.Rows[0].Cells[1].Value);
                 }

             }
             SW.SWRowHeaderNo(GrdBin);
             TxtBinTotalQty.Text = z.ToString();
            ////double h = 5 / 2;
           // //double g = 5 % 2;
        }

        private void BtnBinOK_Click(object sender, EventArgs e)
        {
            try
            {
                Double AccQty = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[15].Value);
                Double RejQty = Convert.ToDouble(TxtBinRJQty.Text);
                Double count = 0.0, count1 = 0.0;
                Double a = 0.0, a1 = 0.0;

                for (int i = 0; i < GrdBin.Rows.Count - 1; i++)
                {
                    if (Convert.ToString(GrdBin.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdBin.Rows[i].Cells[0].Value) == null)
                    {
                        MessageBox.Show("Bin No should not be empty", SW.strCompanyName);
                        GrdBin.Rows[i].Cells[1].Value = 0.00;
                        GrdBin.Rows.Clear();
                        goto Skip;
                    }
                    else
                    {
                        count = Convert.ToDouble(GrdBin.Rows[i].Cells[1].Value);
                        a = a + count;
                        count1 = Convert.ToDouble(GrdBin.Rows[i].Cells[2].Value);
                        a1 = a1 + count1;
                    }
                }
                if (AccQty == a)
                {
                    if (RejQty == a1)
                    {
                        DataTable_Bin();
                        GrdPrd.Visible = false;
                        GrpPart.Visible = true;
                        GrpBin.Visible = false;
                        GrpRejReason.Visible = false;
                        GrdPart.Visible = false;
                        lblhelp.Visible = false;
                        lblhelp1.Visible = false;
                        lbldate.Visible = false;
                        LblInsRow.Visible = false;
                        LblDelRow.Visible = false;
                    }
                    else
                    {
                        MessageBox.Show("Check the Rejection Quantity::" + RejQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                        GrdBin.Focus();
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Check the Accepted Quantity::" + AccQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    GrdBin.Focus();
                    return;
                }

                BL.PrdBinInsert(TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text, TxtBinJobcard.Text,TxtBinItemCode.Text,txtMainItemCode.Text,0,0, "", "BtnProcess",DtAllocate6);
         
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

        private void BtnBinCancel_Click(object sender, EventArgs e)
        {
            try
            {
                GrdPrd.Visible = false;
                GrpPart.Visible = true;
                GrpRejReason.Visible = false;
                GrdPart.Visible = false;
                GrpBin.Visible = false;
                GrdBin.Rows.Clear();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void GrdBin_KeyDown(object sender, KeyEventArgs e)
        {
            Int16 BinRequired = 0;
            BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
            if (BinRequired == 0)
            {

                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdBin, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdBin.CurrentCell.ColumnIndex == 0)
                    {

                        Callsearch("BinNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);

                    }

                }
            }
            //if (e.KeyCode == Keys.F2)
            //{
            //    STRowDelete12(GrdBin);
            //    string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
            //    string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
            //    string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
            //    BinDataDelF2(DtData6, MachineCode, JobCardNo, RetItemCode);
                
            //}
            //if (e.KeyCode == Keys.F3)
            //{
            //    DataGridViewRow DataGrid = new DataGridViewRow();
            //    GrdBin.Rows.Insert(GrdBin.CurrentRow.Index, DataGrid);
            //}
            //SW.SWRowHeaderNo(GrdBin);
        }

        private void STRowDelete12(System.Windows.Forms.DataGridView GV)
        {
            if (!GV.CurrentRow.IsNewRow)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    GV.Rows.Remove(GV.CurrentRow);                    
                }
                else
                {
                    return;
                }
            }
        }


        private void BinDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
        {
            try
            {
                string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData6.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData6.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData6.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                        {
                            DtData6.Rows.Remove(DtData6.Rows[j - 1]);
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


        private void GrdBin_DoubleClick(object sender, EventArgs e)
        {
            
        }

        private void GrdBin_KeyPress(object sender, KeyPressEventArgs e)
        {
            Int16 BinRequired = 0;
            BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
            if (BinRequired == 0)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdBin.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("BinNo");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                        FrmV.Show(this);
                    }

                }
            }
        }

        private void GrdBin_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            Int16 BinRequired = 0;
            BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
            if (BinRequired == 0)
            {
                if (GrdBin.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("BinNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PrdEntry");
                    FrmV.Show(this);
                }
            }




        }

        private void GrdBin_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNo(GrdBin);
        }

        private void GrdBin_Leave(object sender, EventArgs e)
        {
           
        }
        
        private void GrdBin_CellValidated(object sender, DataGridViewCellEventArgs e)
        {

            //double a = Convert.ToDouble(GrdBin.CurrentRow.Cells[1].Value);
            //double b = Convert.ToDouble(GrdBin.CurrentRow.Cells[2].Value);
            //string BinNo = Convert.ToString(GrdBin.CurrentRow.Cells[0].Value);
            //string StkQty ="";

            //StkQty =SW.SWGet_NameThree("Quantity", "Tbl_PArtStock", "JobcardNo", TxtBinJobcard.Text, "ItemCode", TxtBinItemCode.Text, "BinNo", BinNo);
            //double StkQty1=Convert.ToDouble(StkQty);
                 
            //if (b > StkQty1)
            //{
            //    MessageBox.Show("Rejected Quantity should not greater than Accepted Quanty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            //    GrdBin.CurrentRow.Cells[2].Value = 0.00;
            //    GrdBin.CurrentRow.Cells[2].Selected = true;
            //    return;
            //}
            //GrdBin.CurrentRow.Cells[1].Value = StkQty1 - b;    
            //double z = 0.00;
            //for (int i = 0; i <= GrdBin.Rows.Count - 1; i++)
            //{
            //    z = z + Convert.ToDouble(GrdBin.Rows[i].Cells[1].Value);
            //    //SW.SWRowHeaderNo(GrdBin);
            //    TxtBinTotalQty.Text = z.ToString();
               
            //}
           
            
        }

        public void print()
        {
            string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            // string com = TxtLocationCode.Text + TxtEntryNo.Text + "/" + TxtAccYear.Text;
            DataTable DS = new DataTable();
            DS = BL.PrdEntrySelect("GetBarCode", com, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, TxtSJobcard.Text, TxtSItem.Text);
            //  DS = BL.selectShearingProdEntry("GetBarCode", TxtIssueNo.Text, "", com, "", "", TxtSItemCode.Text);
            if (DS.Rows.Count > 0)
            {
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    SW.Readinifile();
                    RptOut = new ReportDocument();
                    string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                    String reportPath = String.Format("{0}" + "Reports\\Bar3.rpt", PathNew);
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
                    string strFormula = "({Tbl_PrdEntBar.BarCode} = '" + data.ToString() + "')";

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
        //public void GenerateBarCode()
        //{
        //    DataTable dt = new DataTable();
        //    DataTable dt1 = new DataTable();

        //    byte[] imgbyte = null;
        //    int Max = DtAllocate6.Rows.Count;
        //    if (Max > 0)
        //    {
        //        for (int i = 0; i < Max; i++)
        //        {
        //            using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
        //            {

        //                string BRCode = DtAllocate6.Rows[i]["BarCode"].ToString();
        //                var rslt = SW.GenerateBarCode(500, 200, BRCode);
        //                rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
        //                imgbyte = ms.ToArray();
        //                dt = BL.PrdEntry(BRCode, TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text, TxtRemark.Text,
        //       SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "InsertBRCode", DtAllocate, DtAllocate1,
        //       DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, TxtLocationCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, DtAllocate6, imgbyte);
        //                //dt = BL.InsertShearingProdEntry(BRCode, TxtEntryDt.Text, TxtIssueNo.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, "InsertBRCode", dt1, DtAllocate1, DtAllocate2, imgbyte);
        //                //dt = BL.BRgeneration("InsertBRCode", BRCode, imgbyte);
        //            }
        //        }

        //    }
        //}

        public void GenerateBarCode()
        {
            DataTable dt = new DataTable();
            DataTable dt1 = new DataTable();


            Int16 BinRequired = 0;
            //BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value), "RetItemCode", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value)));
            //if (BinRequired == 0)
            //{
            //    GrdBin.Columns[0].ReadOnly = false;
            //    GrdBin.Columns[1].ReadOnly = false;
            //    return;

            //}
            //else
            //{
            //    GrdBin.Columns[0].ReadOnly = true;
            //    GrdBin.Columns[1].ReadOnly = true;

            //}

            byte[] imgbyte = null;
            int Max = DtAllocate6.Rows.Count;
            if (Max > 0)
            {
                for (int i = 0; i < Max; i++)
                {

                    if (!string.IsNullOrEmpty(Convert.ToString(DtAllocate6.Rows[i]["BarCode"])))
                    {
                        BinRequired = Convert.ToInt16(SW.SWGet_NameTwo("BinRequired", "Tbl_FlowProcessDt", "ItemCode", Convert.ToString(DtAllocate6.Rows[i]["PartNo"]), "RetItemCode", Convert.ToString(DtAllocate6.Rows[i]["RetItemCode"])));
                        if (BinRequired == 1)
                        {
                            using (System.IO.MemoryStream ms = new System.IO.MemoryStream())
                            {

                                string BRCode = DtAllocate6.Rows[i]["BarCode"].ToString();
                                var rslt = SW.GenerateBarCode(500, 200, BRCode);
                                rslt.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                                imgbyte = ms.ToArray();
                                dt = BL.PrdEntry(BRCode, TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text, TxtRemark.Text,
                            SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), "InsertBRCode", DtAllocate, DtAllocate1,
                              DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, TxtLocationCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, DtAllocate6, imgbyte, DtAllocate7, DtAllocate8);
                                //dt = BL.InsertShearingProdEntry(BRCode, TxtEntryDt.Text, TxtIssueNo.Text, _intIncNo.ToString(), TxtAccYear.Text, TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrUserName, "InsertBRCode", dt1, DtAllocate1, DtAllocate2, imgbyte);
                                //dt = BL.BRgeneration("InsertBRCode", BRCode, imgbyte);
                            }
                        }
                        else
                        {

                        }

                    }
                }

            }
        }
       

    private void GrdBin_CellEndEdit(object sender, DataGridViewCellEventArgs e)
    {
        double a = Convert.ToDouble(GrdBin.CurrentRow.Cells[1].Value);
        double b = Convert.ToDouble(GrdBin.CurrentRow.Cells[2].Value);
        string BinNo = Convert.ToString(GrdBin.CurrentRow.Cells[0].Value);
        string OpNo;
        int PrevOpNo = 0;
        string StkQty = "0.0";

        OpNo=SW.SWGet_Name("OpNo","Tbl_FlowProcessDt","RetItemCode",TxtBinItemCode.Text);

        if (string.IsNullOrEmpty(StkQty))
        {
            OpNo="0.0";
        }

        PrevOpNo = Convert.ToInt16(OpNo) - 10;  

        if (Convert.ToInt16(OpNo)>10)
        {
            string PrevCode = SW.SWGet_NameTwo("RetItemCode", "Tbl_FlowProcessDt", "OpNo",PrevOpNo.ToString(),"ItemCode",txtMainItemCode.Text);
            StkQty = SW.SWGet_NameThree("Quantity", "Tbl_PArtStock", "JobcardNo", TxtBinJobcard.Text, "ItemCode",PrevCode.ToString(), "BinNo", BinNo);
            if (string.IsNullOrEmpty(StkQty))
            {
                StkQty = "0.0";
            }

        }
        else
        {
            StkQty = a.ToString();
        }
        if (b > Convert.ToDouble(StkQty))
        {
            MessageBox.Show("Rejected Quantity should not greater than Accepted Quanty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            GrdBin.CurrentRow.Cells[2].Value = 0.00;
            GrdBin.CurrentRow.Cells[2].Selected = true;
            return;
        }
        GrdBin.CurrentRow.Cells[1].Value = Convert.ToDouble(StkQty) - b;     
       
    }

    private void groupBox1_Enter(object sender, EventArgs e)
    {

    }

    private void BtnToolOk_Click(object sender, EventArgs e)
    {
        try
        {
            
            Double count = 0.0;
            Double a = 0.0;

            //for (int i = 0; i < GrdReason.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == "" || Convert.ToString(GrdReason.Rows[i].Cells[0].Value) == null)
            //    {
            //        MessageBox.Show("Reason Code should not be empty", SW.strCompanyName);
            //        GrdReason.Rows[i].Cells[2].Value = 0.00;
            //        GrdReason.Rows.Clear();
            //        goto Skip;
            //    }
            //    else
            //    {
            //        count = Convert.ToDouble(GrdReason.Rows[i].Cells[2].Value);
            //        a = a + count;
            //    }
            //}
            //if (Hrs == a)
            {
               // DataTable_Tool();
                GrdPrd.Visible = false;
                GrpPart.Visible = true;
                GrpTool.Visible = false;
                GrpIdle.Visible = false;
                GrdPart.Visible = false;
                lblhelp.Visible = false;
                lblhelp1.Visible = false;
                lbldate.Visible = false;
                LblInsRow.Visible = false;
                LblDelRow.Visible = false;
            }
        //    else
        //    {
        //        MessageBox.Show("Check the Idle Hours::" + Hrs, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        //        GrdReason.CurrentRow.Cells[2].Selected = true;
        //    }
        //Skip:
        //    return;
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
        try
        {
            GrdPrd.Visible = false;
            GrpPart.Visible = true;
            GrpRejReason.Visible = false;
            GrdPart.Visible = false;
            GrpTool.Visible = false;
            GrdTool.Rows.Clear();
        }
        catch (Exception ex)
        {
            System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            MessageBox.Show(ex.Message.ToString());
        } 
    }

    private void FillToolGrid(DataTable DataTab, string st)
    {
        try
        {
            if (!string.IsNullOrEmpty(Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value)))
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData7")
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

                        if ((DtData7.Rows[inti]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData7.Rows[inti]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)) & (DtData7.Rows[inti]["JobCardNo"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value))  & (DtData7.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value)))
                        {
                            GrdTool.Rows.Add();
                            GrdTool.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["ToolCode"].ToString();
                            GrdTool.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["ToolName"].ToString();
                            GrdTool.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["ToolLife"].ToString();
                            intr += 1;
                        }
                    }
                    TxtBinTotalQty.Text = z.ToString();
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

    public void DataTable_Tool()
    {
        try
        {
            string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            ToolDataDel(DtData7);

            for (int i = 0; i < GrdTool.RowCount - 1; i++)
            {
                DRow7 = DtData7.NewRow();
                DRow7["ProductionNo"] = Convert.ToString(com);
                DRow7["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                DRow7["JobCardNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                DRow7["ItemCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);

                DRow7["ToolCode"] = Convert.ToString(GrdTool.Rows[i].Cells[0].Value);
                DRow7["ToolName"] = Convert.ToString(GrdTool.Rows[i].Cells[1].Value);
                DRow7["ToolLife"] = Convert.ToString(GrdTool.Rows[i].Cells[2].Value);
                DRow7["SINO"] = Convert.ToInt16(i + 1);
                DRow7["RowNo"] = Convert.ToInt16(GrdJobcard.CurrentCell.RowIndex + 1);
                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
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
            VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT2.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    string JobCardNo = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    string RetItemCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value);
                    if ((DtData7.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData7.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData7.Rows[j - 1]["ItemCode"].ToString() == RetItemCode)))
                    {
                        DtData7.Rows.Remove(DtData7.Rows[j - 1]);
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
    private void ToolDataDelF2Out(DataTable DT2, String MachineCode)
    {
        try
        {
            string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT2.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData7.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData7.Rows[j - 1]["MachineCode"].ToString() == MachineCode)))
                    {
                        DtData7.Rows.Remove(DtData7.Rows[j - 1]);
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
    private void ToolDataDelF2(DataTable DT2, String MachineCode, String JobCardNo, String RetItemCode)
    {
        try
        {
            string VntSchNo = Convert.ToString(TxtLocationCode.Text) + Convert.ToString(TxtEntryno.Text) + "/" + Convert.ToString(TxtAccYear.Text);
            int j = 0;
            j = DT2.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    if ((DtData7.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & (DtData7.Rows[j - 1]["MachineCode"].ToString() == MachineCode) & (DtData7.Rows[j - 1]["JobCardNo"].ToString() == JobCardNo) & (DtData7.Rows[j - 1]["RetItemCode"].ToString() == RetItemCode)))
                    {
                        DtData7.Rows.Remove(DtData7.Rows[j - 1]);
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

    private void button2_Click(object sender, EventArgs e)
    {
        DataSet DS = new DataSet();
        string a=SW.SWDateNow().ToString("dd/MM/yyyy");
        DS = BL.SelectDespatch("Fill", a, "");
        int row = DS.Tables[0].Rows.Count;
        if (row > 0)
        {
            DespatchPlan PlanStock = new DespatchPlan();
            PlanStock.Show();
            PlanStock.BringToFront();
        }
    }

    private void bindGradeDrop(string stdvalue)
    {
        //DataTable dt1 = null;
        //dt1 = BL.StandardMaster(stdvalue, "", SWOT_MFG.MdlAuto.StrUserName, "", "SelectGrade", "");

        //DataRow dr = dt1.NewRow();
        //dr["GradeName"] = "Select";
        //dr["GradeCode"] = 0;
        //dt1.Rows.InsertAt(dr, 0);

        //TxtGrade.DataSource = dt1;
        //TxtGrade.ValueMember = "GradeCode";
        //TxtGrade.DisplayMember = "GradeName";
    }

    private void CmbShift_SelectedIndexChanged(object sender, EventArgs e)
    {
    //    if (CmbShift.SelectedValue != null)
    //    {
    //        bindGradeDrop(CmbShift.SelectedValue.ToString());
    //    }
    //    if (CmbShift.SelectedValue != "")
    //    {
    //        DataTable dt1 = null;
    //        dt1 = BL.StandardMaster(CmbShift.Text, "", SWOT_MFG.MdlAuto.StrUserName, "", "SelectDensity", "");

    //        if (dt1.Rows.Count > 0)
    //        {
    //            TxtDensity.Text = dt1.Rows[0]["Density"].ToString();
    //        }
    //    }
    }

    private void CmbShift_Enter(object sender, EventArgs e)
    {
        try
        {
            String StrGradeName = "";
            CmbShift.Items.Clear();
            DataTable Dt = new DataTable();
            Dt = BL.SelectShiftMaster("", "Fill");
            if (Dt.Rows.Count > 0)
            {
                for (int i = 0; i < Dt.Rows.Count; i++)
                {
                    StrGradeName = Dt.Rows[i]["ShiftName"].ToString();

                    if (StrGradeName != "" && StrGradeName != null)
                    {
                        CmbShift.Items.Add(StrGradeName);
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

    private void txtstarttime_TextChanged(object sender, EventArgs e)
    {

    }

  

    private void GrdJobcard_CellEndEdit(object sender, DataGridViewCellEventArgs e)
    {
        if (GrdJobcard.CurrentCell.ColumnIndex == 9)
        {
           

        }
    }

    private void GrdJobcard_KeyUp(object sender, KeyEventArgs e)
    {

    }

    private void GrdJobcard_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
    {

    }

    private void GrdJobcard_PreviewKeyDown(object sender, PreviewKeyDownEventArgs e)
    {

    }

    private void GrdJobcard_CellValueNeeded(object sender, DataGridViewCellValueEventArgs e)
    {

    }

    private void GrdJobcard_CellValuePushed(object sender, DataGridViewCellValueEventArgs e)
    {

    }

    private void GrdJobcard_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
    {

    }

    private void FillTool()
    {
        TxtToolPrdNo.Text = TxtLocationCode.Text + TxtEntryno.Text + '/' + TxtAccYear.Text;
        TxtToolPrdDate.Text = TxtEntryDt.Text;
        TxtToolItemCode.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
        TxtToolItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtToolItemCode.Text);
        TxtToolJobCardNo.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
        TxtToolQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[14].Value);
  

        if (DtData7.Rows.Count >= 1)
        {
            FillToolGrid(DtData7, "DtData7");
        }
        else
        {
            GrdTool.Rows.Clear();
            DataTable D = new DataTable();
            D = BL.PrdEntrySelect("Tool", "", "", "", "", Convert.ToString(GrdJobcard.CurrentRow.Cells[4].Value), Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value));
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
        //MainVisibleStatus("Disable", this);    
        DataTable_Tool();
    }

    private void GrpPart_Enter(object sender, EventArgs e)
    {

    }

    private void lblhelp_Click(object sender, EventArgs e)
    {

    }

    private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
    {
        try
        {
            if (Convert.ToDouble(GrdJobcard.CurrentRow.Cells[15].Value) > 0)
            {


                GrdDissAssem.Rows.Count = 1;
                GrpDisasem.BringToFront();
                GrdDissAssem.BringToFront();
                GrpDisasem.Visible = true;
                GrdDissAssem.Visible = true;

                TxtDisJobcardNo.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                TxtDisItemCode.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                TxtDisassmQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[15].Value);

                if (DtData8.Rows.Count >= 1)
                {
                    FillInnerDis(DtData8, "DtData8");
                }

                if (BtnSubmit.Text == "&Submit")
                {
                    GrdDissAssem.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.PrdEntrySelect("SelectBom", "", "", "", "", "", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value));

                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            GrdDissAssem.Rows.Add();
                            GrdDissAssem[i + 1, 1] = dt.Rows[i]["MaterialCode"].ToString();
                            GrdDissAssem[i + 1, 2] = dt.Rows[i]["Quantity"].ToString();
                            GrdDissAssem[i + 1, 3] = "0.00";
                            GrdDissAssem[i + 1, 5] = dt.Rows[i]["PhyQty"].ToString();
                        }
                    }
                    SW.SWRowHeaderNoComp(GrdDissAssem);
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message.ToString());
        }
    }

    private void BtnDisOk_Click(object sender, EventArgs e)
    {
        try
        {
            string com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            InnerDataDelete(DtData8);

            for (int i = 1; i < GrdDissAssem.Rows.Count; i++)
            {

                if (Convert.ToBoolean(GrdDissAssem[i, 4]) == true)
                {
                    DRow8 = DtData8.NewRow();
                    DRow8["ProductionNo"] = Convert.ToString(com);
                    DRow8["MachineCode"] = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    DRow8["JobCardNo"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    DRow8["ItemCode"] = Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value);
                    DRow8["MaterialCode"] = Convert.ToString(GrdDissAssem[i, 1]);
                    DRow8["Norms"] = Convert.ToString(GrdDissAssem[i, 2]);
                    DRow8["DisAssemblyWgt"] = Convert.ToString(GrdDissAssem[i, 3]);
                    DRow8["DisAsmType"] = Convert.ToString(GrdDissAssem[i, 4]);
                    DRow8["PhysicalStock"] = Convert.ToString(GrdDissAssem[i, 5]);
                    DRow8["DisAssemblyQty"] = TxtDisassmQty.Text;
                    DRow8["SlNo"] = Convert.ToInt16(i + 1);
                    DRow8["RowNo"] = Convert.ToInt16(i + 1);
                    DtData8.Rows.Add(DRow8);
                    DtAllocate8 = DtData8;
                }
            }

            GrpDisasem.SendToBack();
            GrdDissAssem.SendToBack();
            GrpDisasem.Visible = false;
            GrdDissAssem.Visible = false;
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message.ToString());
        }
    }

    private void BtnDisCncl_Click(object sender, EventArgs e)
    {
        GrdDissAssem.Rows.Count = 1;
        GrpDisasem.SendToBack();
        GrdDissAssem.SendToBack();
        GrpDisasem.Visible = false;
        GrdDissAssem.Visible = false;
    }

    private void TxtDisassmQty_Validated(object sender, EventArgs e)
    {
        for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
        {
            Double Accty = Convert.ToDouble(GrdJobcard.Rows[i].Cells[15].Value);
            if (Convert.ToDouble(TxtDisassmQty.Text) > Accty)
            {
                MessageBox.Show("DissAssembly Qty Should not be greater than Accepted Qty", SW.strCompanyName);
                TxtDisassmQty.Text = Convert.ToString(GrdJobcard.Rows[i].Cells[15].Value);
                return;
            }
        }
    }

    private void TxtDisassmQty_Leave(object sender, EventArgs e)
    {
        try
        {
            Double Accty = Convert.ToDouble(GrdJobcard.CurrentRow.Cells[15].Value);
            if (Convert.ToDouble(TxtDisassmQty.Text) > Accty)
            {
                MessageBox.Show("DissAssembly Qty Should not be greater than Accepted Qty", SW.strCompanyName);
                TxtDisassmQty.Text = Convert.ToString(GrdJobcard.CurrentRow.Cells[15].Value);
                return;
            }
            else
            {
                GrdDissAssem.Rows.Count = 1;
                DataTable dt = new DataTable();
                dt = BL.PrdEntrySelect("SelectBom", "", "", "", "", "", Convert.ToString(GrdJobcard.CurrentRow.Cells[1].Value));

                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        GrdDissAssem.Rows.Add();
                        GrdDissAssem[i + 1, 1] = dt.Rows[i]["MaterialCode"].ToString();
                        GrdDissAssem[i + 1, 2] = dt.Rows[i]["Quantity"].ToString();
                        GrdDissAssem[i + 1, 3] = "0.00";
                        GrdDissAssem[i + 1, 5] = dt.Rows[i]["PhyQty"].ToString();
                    }
                }
                SW.SWRowHeaderNoComp(GrdDissAssem);
            }
        }

        catch (Exception ex)
        {
            MessageBox.Show(ex.Message.ToString());
        }

    }

    private void GrdDissAssem_Click(object sender, EventArgs e)
    {
       
    }

    private void TxtDisassmQty_KeyPress(object sender, KeyPressEventArgs e)
    {
        e.Handled = !char.IsDigit(e.KeyChar) && !char.IsControl(e.KeyChar);
    }

    private void GrdPart_CellContentClick(object sender, DataGridViewCellEventArgs e)
    {
        try
        {
           
        }
        catch (Exception ex)
        {
            System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            System.Diagnostics.StackFrame sf = st.GetFrame(0);
            MessageBox.Show(ex.Message.ToString());
        } 
    }

    private void InnerDataDelete(DataTable DT8)
    {
        try
        {
            string VntSchNo;
            VntSchNo = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            int j = 0;
            j = DT8.Rows.Count;
            if ((j > 0))
            {
                while ((j > 0))
                {
                    string MachineCode = Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value);
                    if ((DtData8.Rows[j - 1]["ProductionNo"].ToString() == VntSchNo & DtData8.Rows[j - 1]["MachineCode"].ToString() == MachineCode))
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

    public void DisplayDesaeembly(String Type, String ProductionNo)
    {
        try
        {
            String com = TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text;
            DtData8 = BL.PrdEntrySelect(Type, ProductionNo, "", "", "", "", "");
        }
        catch (Exception ex)
        {
            System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            MessageBox.Show(ex.Message.ToString());
        }
    }

    private void FillInnerDis(DataTable DataTab, string st)
    {
        try
        {
            try
            {
                if (Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value) != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData8")
                    {
                        GrdDissAssem.Rows.Count = 1;
                        int i = 0;
                        int j = 0;
                        j = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;

                        for (i = 0; i <= j - 1; i++)
                        {
                            if ((DtData8.Rows[i]["ProductionNo"].ToString() == TxtLocationCode.Text + TxtEntryno.Text + "/" + TxtAccYear.Text.Trim()) & (DtData8.Rows[i]["MachineCode"].ToString() == Convert.ToString(GrdPrd.CurrentRow.Cells[0].Value)))
                            {
                                GrdDissAssem.Rows.Add();
                                GrdDissAssem[i + 1, 1] = DtData8.Rows[i]["MaterialCode"].ToString();
                                GrdDissAssem[i + 1, 2] = DtData8.Rows[i]["Norms"].ToString();
                                GrdDissAssem[i + 1, 3] = DtData8.Rows[i]["DisAssemblyWgt"].ToString();
                                GrdDissAssem[i + 1, 4] = DtData8.Rows[i]["DisAsmType"].ToString();
                                GrdDissAssem[i + 1, 5] = DtData8.Rows[i]["PhysicalStock"].ToString();
                            }
                        }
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
        catch (Exception ex)
        {
            System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
            System.Diagnostics.StackFrame sf = strace.GetFrame(0);
            MessageBox.Show(ex.Message.ToString());
        }
    }

    }
}






