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
    public partial class FrmNPDPrdEnt : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();       
        String StrAction, ErrorResult;
        int _intIncNo;

        DataTable DtData = new DataTable();
        DataRow DRow;

        public FrmNPDPrdEnt()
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


        private void FrmRwPrdEnt_KeyPress(object sender, KeyPressEventArgs e)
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        private void FrmRwPrdEnt_Load(object sender, EventArgs e)
        {
            try
            {
                label1.Visible = false;
                TxtUnit.Visible = false;
                CodeGen();
                SW.SWGridColor(GrdType);
                SW.SWRowHeaderNo(GrdType);  
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                CodeGen();
                //FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            } 
        }

        protected void CodeGen()
        {
            try
            {
                
                    TxtAccYear.Text = MdlAuto.StrAccYearNew;
                    _intIncNo = SW.SWGetMaxCode1("Tbl_NPDPrtEntryHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", TxtAccYear.Text);
                    // TxtEntryno.Text ="PE"+ Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryno.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                    TxtEntryDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                    if (SW.SWValidateDate(Convert.ToDateTime(TxtEntryDt.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtEntryDt.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    }

                    CmbProdType.Enabled = true;

                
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

                    _intIncNo = SW.SWGetMaxCode1("Tbl_NPDPrtEntryHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", TxtAccYear.Text);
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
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
                DataRow DRow3 = null;
                DtData3.Columns.Add(new DataColumn("ProductionNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("JobCardNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PartName", typeof(string)));
                //DtData3.Columns.Add(new DataColumn("MachineCode", typeof(string)));
                //DtData3.Columns.Add(new DataColumn("MachineName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("OperatorCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("OperatorName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ToolCode", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("StartTime", typeof(string)));
                DtData3.Columns.Add(new DataColumn("EndTime", typeof(string)));
                DtData3.Columns.Add(new DataColumn("IdleHours", typeof(string)));
               // DtData3.Columns.Add(new DataColumn("ToolName", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PendingQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("AcceptQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("PrdQty", typeof(string)));
                //DtData3.Columns.Add(new DataColumn("RejectQty", typeof(string)));
                //DtData3.Columns.Add(new DataColumn("ReworkQty", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Uom", typeof(string)));
                DtData3.Columns.Add(new DataColumn("ProdHours", typeof(string)));
                DtData3.Columns.Add(new DataColumn("UPH", typeof(string)));
                DtData3.Columns.Add(new DataColumn("UPM", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SINO", typeof(int)));

                for (int i = 0; i < GrdJobcard.RowCount - 1; i++)
                {
                    DRow3 = DtData3.NewRow();
                    DRow3["ProductionNo"] = Convert.ToString(com);
                    DRow3["JobCardNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[0].Value);
                    DRow3["PartNo"] = Convert.ToString(GrdJobcard.Rows[i].Cells[1].Value);
                    DRow3["PartName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[2].Value);
                
                    DRow3["OperatorCode"] = Convert.ToString(GrdJobcard.Rows[i].Cells[7].Value);
                    DRow3["OperatorName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[8].Value);
                    DRow3["ToolCode"] = Convert.ToString(GrdJobcard.Rows[i].Cells[9].Value);
                    DRow3["ToolName"] = Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value);

                    DRow3["StartTime"] = Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value);
                    DRow3["EndTime"] = Convert.ToString(GrdJobcard.Rows[i].Cells[12].Value);
                    DRow3["IdleHours"] = Convert.ToString(GrdJobcard.Rows[i].Cells[13].Value);

                    DRow3["PendingQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[14].Value);
                    DRow3["PrdQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[15].Value);
                    DRow3["AcceptQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[16].Value);
                    //DRow3["ReworkQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[10].Value);
                    //DRow3["RejectQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[11].Value);
                    DRow3["Uom"] = Convert.ToString(GrdJobcard.Rows[i].Cells[17].Value);
                    DRow3["ProdHours"] = Convert.ToString(GrdJobcard.Rows[i].Cells[18].Value);
                    DRow3["UPH"] = Convert.ToString(GrdJobcard.Rows[i].Cells[19].Value);
                    DRow3["UPM"] = Convert.ToString(GrdJobcard.Rows[i].Cells[20].Value);
                    DRow3["Type"] = Convert.ToString(GrdJobcard.Rows[i].Cells[3].Value);
                    DRow3["SINO"] = Convert.ToInt32(i + 1);
                    //DRow3["StockQty"] = Convert.ToString(GrdJobcard.Rows[i].Cells[7].Value);
                    DtData3.Rows.Add(DRow3);
                    DtAllocate3 = DtData3;
                }
                DtAllocate3 = DtData3;
                //DtAllocate1 = DtData1;
                //DtAllocate2 = DtData2;
                

                

                DtInsert = BL.PrdEntryNPD(com.ToString(), TxtEntryDt.Text, _intIncNo.ToString(), TxtAccYear.Text, CmbShift.Text,TxtRemarks.Text,
                Type, DtAllocate3, TxtLocationCode.Text, CmbProdType.Text, Cmbjobcardtype.Text, TxtUnit.Text, TxtMachine.Text,TxtMachineName.Text);

                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                 if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Entry No : " + Convert.ToInt16(TxtEntryno.Text) + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //GenerateBarCode();
                    //print();
                    DtData.Rows.Clear();
                 
                    SW.SWCntrlsClear(this);

                    SW.SetFunctionalrights("Production", "Npd Production Entry");
                    StrAction = "Save";
                    GrdJobcard.Rows.Clear();
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    CmbProdType.Text = "FG";
                    CmbProdType.Enabled = true;
                    TxtFrom.Text = "01/04/" + SW.AccountYear().Substring(0, 4);
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                     FillGrid();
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

       

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":
                        String StrSql = "SELECT distinct A.LocationCode,A.LocationName FROM Tbl_Location A where 1=1";
                        SW.SWComSearch(StrSql, "Location", "A.LocationCode", "A.LocationName", this, "where", "Location Code", "Location Name", "ASC", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Machine":
                        SW.SWComSearch("select MachineCode,MachineName from Tbl_MachineHd", "Machine", "MachineCode", "MachineName", this, "", "Machine Code", "Machine Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "JobCard":
                       // SW.SWComSearch("select distinct a.JobCardNo,a.ItemCode,a.ItemName,b.JobCardQty  from ViwJobCardProdPndNew a,ViwJobCard b where a.JobCardNo=b.SubAssJobCardNo and b.ProductType='FG' and b.JCStatus=0 ", "JobCard", "a.JobCardNo","a.ItemCode", this, "where", "JobCard No", "Product Code", "Desc", "a.ItemName", "Product Name", "b.JobCadQty", "JobCard Qty", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct b.JobCardNo,b.ItemCode,b.ItemName,b.BOMQty  from viwnpdjobcardpnd b ", "JobCard", "b.JobCardNo", "b.ItemCode", this, "", "JobCard No", "Product Code", "Desc", "b.ItemName", "Product Name", "b.BOMQty", "Pending Qty", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Tool":
                        // SW.SWComSearch("select ToolCode,ToolName from Tbl_Tool", "Tool", "ToolCode", "ToolName", this, "", "Tool Code", "Tool Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        SW.SWComSearch("select Itemcode,ItemName from Tbl_ToolMasterHd", "Tool", "Itemcode", "ItemName", this, "", "Tool Code", "Tool Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "Operation":
                        // SW.SWComSearch("select ToolCode,ToolName from Tbl_Tool", "Tool", "ToolCode", "ToolName", this, "", "Tool Code", "Tool Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                        SW.SWComSearch("select distinct OperationCode,OperationName  from Tbl_Operation where 1=1", "Operation", "OperationCode", "OperationName", this, "", "Operation Code", "Operation Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ProductionNo":
                        SW.SWComSearch("select ProductionNo,ProductionDate from Tbl_NPDPrtEntryHd", "ProductionNo", "ProductionNo", "ProductionDate", this, "", "Production No", "Production Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    case "ItemCode":
                        SW.SWComSearch("select PartNo,PartName from Tbl_NPDPrtEntryDt where ProductionNo='" + TxtSProduct.Text + "' ", "ItemCode", "PartNo", "PartName", this, "", "Item Code", "Item Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
        private void FillGrid()
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.NPDPrdEntrySelect("FillGrid","", "", "");

                if (DTFillGrid.Rows.Count > 0)
                {
                    GrdType.DataSource = DTFillGrid;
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
        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            try
            {
                int RowCount = GrdJobcard.RowCount;
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {

                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        CmbProdType.Text = "FG";
                        Cmbjobcardtype.SelectedIndex = 0;
                        CmbShift.Focus();
                        break;
                    case "Machine":
                        TxtMachine.Text = FrmView.listvar;
                        TxtMachineName.Text = FrmView.ListSubVar;                       
                        break;

                    case "JobCard":
                        
                        GrdJobcard.Rows.Add();
                        GrdJobcard.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                        GrdJobcard.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                        GrdJobcard.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                        GrdJobcard.Rows[RowCount - 1].Cells[14].Value = FrmView.ListSubVar2;
                       
                        break;
                    case "Operation":
                        // RowCount = GrdJobcard.RowCount;
                             //GrdJobcard.Rows.Add();
                            //RowCount = GrdJobcard.RowCount;
                        RowCount = GrdJobcard.RowCount;
                        if ((GrdJobcard.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", ""), 1))

                            //if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                            //{
                            //    RowCount = GrdIssue.RowCount;
                            //int RowCount1 = GrdJobcard.RowCount;
                            GrdJobcard.Rows[RowCount - 1].Cells[7].Value = FrmView.listvar;
                            GrdJobcard.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar;
                            // }
                        }
                        else
                        {
                            //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpNo", (OpNo - 10).ToString(), "", ""), 1))

                            GrdJobcard.CurrentRow.Cells[7].Value = FrmView.listvar; // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                            GrdJobcard.CurrentRow.Cells[8].Value = FrmView.ListSubVar; // SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                                //GrdIssue.CurrentRow.Cells[3].Value = "1";

                           
                        }
                        //int RowCount1 = GrdJobcard.RowCount;
                        //GrdJobcard.Rows[RowCount1 - 1].Cells[7].Value = FrmView.listvar;
                        //GrdJobcard.Rows[RowCount1 - 1].Cells[8].Value = FrmView.ListSubVar;
                      
                    break;
                     case "Tool":
                          RowCount = GrdJobcard.RowCount;
                        if ((GrdJobcard.CurrentCell.RowIndex + 1) == RowCount)
                        {
                   
                           GrdJobcard.Rows[RowCount - 1].Cells[9].Value = FrmView.listvar;
                           GrdJobcard.Rows[RowCount - 1].Cells[10].Value = FrmView.ListSubVar;
                        }
                        else
                        {
                            //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpNo", (OpNo - 10).ToString(), "", ""), 1))

                            GrdJobcard.CurrentRow.Cells[9].Value = FrmView.listvar; // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                            GrdJobcard.CurrentRow.Cells[10].Value = FrmView.ListSubVar; // SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                            //GrdIssue.CurrentRow.Cells[3].Value = "1";


                        }

                    break;
                     case "ProductionNo":
                    TxtSProduct.Text = FrmView.listvar;
                    //TxtMachineName.Text = FrmView.ListSubVar;
                    break;
                     case "ItemCode":
                    TxtSItemName.Text = FrmView.listvar;
                    //TxtMachineName.Text = FrmView.ListSubVar;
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

      
        private void TxtLocationCode_DoubleClick_1(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtLocationCode_KeyDown_1(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtLocationCode_KeyPress_1(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtLocationCode_Leave_1(object sender, EventArgs e)
        {
            lblhelp.Visible = false;
        }

        private void TxtMachine_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void TxtMachine_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtMachine_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Machine");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtMachine_Enter(object sender, EventArgs e)
        {
            label7.Visible = true;
        }

        private void TxtMachine_Leave(object sender, EventArgs e)
        {
          
            label7.Visible = false;
        }

        private void GrdJobcard_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                }

                if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 9)
                {
                    Callsearch("Tool");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void GrdJobcard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                //int a = Convert.ToInt16(GrdPart.SelectedRows);
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdJobcard, 0, 13);
                }

                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                        FrmV.Show(this);
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                        FrmV.Show(this);
                    }
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 9)
                {
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Tool");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                        FrmV.Show(this);
                    }
                }
                if (e.KeyCode == Keys.F2)
                {
                    String MachineCode;
                    MachineCode = Convert.ToString(GrdJobcard.CurrentRow.Cells[0].Value);
                    //InnerDataDelF2(DtData1, MachineCode);
                    //ReasonDataDelF2Out(DtData2, MachineCode);
                    //RewReasonDataDelF2Out(DtData4, MachineCode);
                    //RejReasonDataDelF2Out(DtData5, MachineCode);
                    //ToolDataDelF2Out(DtData7, MachineCode);
                    SW.STRowDelete(GrdJobcard);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdJobcard.Rows.Insert(GrdJobcard.CurrentRow.Index, DataGrid);
                }

                SW.SWRowHeaderNo(GrdJobcard);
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
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                        FrmV.Show(this);
                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                    {
                        Callsearch("Operation");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                        FrmV.Show(this);
                    }
                    if (GrdJobcard.CurrentCell.ColumnIndex == 9)
                    {
                        Callsearch("Tool");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

                //    DataTable DtInc = new DataTable();
                //    DataTable DtMaxInc = new DataTable();

                //    DtInc = BL.PrdEntrySelect("IncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "", "", "");
                //    DtMaxInc = BL.PrdEntrySelect("MaxIncNo", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value), "", "", "", "", "");

                //    if (DtInc.Rows.Count > 0 && DtMaxInc.Rows.Count > 0)
                //    {
                //        string VarInc = DtInc.Rows[0]["IncNo"].ToString();
                //        string VarIncMax = DtMaxInc.Rows[0]["IncNo"].ToString();

                //        if (VarInc != VarIncMax)
                //        {
                //            MessageBox.Show("Update not allow", CompanyName);
                //            StrAction = "Update";
                //            return;

                //        }
                //    }


                //    StrAction = "Update";
                //}
                //if (TxtEntryno.Text == "")
                //{
                //    MessageBox.Show("Rework No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //    TxtEntryno.Focus();
                }
               
                    //if (SW.ValidateForm(this))
                    //{
                        


                    //        //BtnProcess_Click(sender, e);
                    //        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //        {
                    //            ChangeRecord(StrAction);
                    //        }
                        
                    //}
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdJobcard))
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
                System.Diagnostics.StackTrace strace = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = strace.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Production", "Npd Production Entry");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    DtData.Rows.Clear(); 
                    GrdJobcard.Rows.Clear();                
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    TxtLocationCode.Focus();
                    //FillGrid();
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

        private void Dtp1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEntryDt.Text = Convert.ToDateTime(Dtp1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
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
        }

        private void TxtSProduct_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("ProductionNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                FrmV.Show(this);
            }
        }

        private void TxtSProduct_Enter(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtSProduct_Leave(object sender, EventArgs e)
        {
            label10.Visible = true;
        }

        private void TxtSProduct_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ProductionNo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtSProduct_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ProductionNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtSItemName_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("ItemCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                FrmV.Show(this);
            }
        }

        private void TxtSItemName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSItemName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ItemCode");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void TxtSItemName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ItemCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                //GrdType.Rows.Clear();
                DataTable DTFillGrid = new DataTable();
                DTFillGrid = BL.NPDPrdEntrySelect("TxtChanged", TxtSProduct.Text, TxtFrom.Text,TxtTo.Text);


                if (DTFillGrid.Rows.Count > 0)
                {
                    GrdType.DataSource = DTFillGrid;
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdJobcard_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdJobcard.CurrentCell.ColumnIndex == 0)
                {
                    Callsearch("JobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                }

                if (GrdJobcard.CurrentCell.ColumnIndex == 7)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
                    FrmV.Show(this);
                }
                if (GrdJobcard.CurrentCell.ColumnIndex == 9)
                {
                    Callsearch("Tool");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "NPDPrdEntry");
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

        private void GrdJobcard_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdJobcard.RowCount > 1)
            {
                LblDelRow.Visible = true;
            }
            else
            {
                LblDelRow.Visible = false;
            }
            LblInsRow.Visible = true;

        }

        private void GrdJobcard_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdJobcard.RowCount > 1)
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

        public void DisplayDtTable(String Type, String ProductionNo)
        {
            try
            {
                              
                DataTable dt = new DataTable();
                Type="Selectdt";
                dt = BL.NPDPrdEntrySelect(Type, ProductionNo, "", "");
                if (dt.Rows.Count > 0)
                {
                 
                    GrdJobcard.Rows.Clear();
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {                   
                        GrdJobcard.Rows.Add();
                        GrdJobcard.Rows[i].Cells[0].Value = dt.Rows[i]["JobCardNo"].ToString();
                        GrdJobcard.Rows[i].Cells[1].Value = dt.Rows[i]["PartNo"].ToString();
                        GrdJobcard.Rows[i].Cells[2].Value = dt.Rows[i]["PartName"].ToString();
                        GrdJobcard.Rows[i].Cells[3].Value = dt.Rows[i]["Type"].ToString();
                        GrdJobcard.Rows[i].Cells[7].Value = dt.Rows[i]["OperatorCode"].ToString();
                        GrdJobcard.Rows[i].Cells[8].Value = dt.Rows[i]["OperatorName"].ToString();
                        GrdJobcard.Rows[i].Cells[9].Value = dt.Rows[i]["ToolCode"].ToString();
                        GrdJobcard.Rows[i].Cells[10].Value = dt.Rows[i]["ToolName"].ToString();
                        GrdJobcard.Rows[i].Cells[11].Value = dt.Rows[i]["StartTime"].ToString();
                        GrdJobcard.Rows[i].Cells[12].Value = dt.Rows[i]["EndTime"].ToString();
                        GrdJobcard.Rows[i].Cells[13].Value = dt.Rows[i]["IdleHours"].ToString();
                        GrdJobcard.Rows[i].Cells[14].Value = dt.Rows[i]["PendingQty"].ToString();
                        GrdJobcard.Rows[i].Cells[15].Value = dt.Rows[i]["PrdQty"].ToString();
                        GrdJobcard.Rows[i].Cells[16].Value = dt.Rows[i]["AcceptQty"].ToString();
                        GrdJobcard.Rows[i].Cells[18].Value = dt.Rows[i]["ProdHours"].ToString();                      
                        GrdJobcard.Rows[i].Cells[19].Value = dt.Rows[i]["UPH"].ToString();
                        GrdJobcard.Rows[i].Cells[20].Value = dt.Rows[i]["UPM"].ToString();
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

        public void DisplayHeaderTable(String Type, String ProductionNo)
        {
            try
            {
                
                DataTable dt = new DataTable();
                dt = BL.NPDPrdEntrySelect("SelectHd", ProductionNo,"","");
                if (dt.Rows.Count > 0)
                {
                    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                    {
                        TxtAccYear.Text =  dt.Rows[i]["AccYear"].ToString();
                        if (Convert.ToString(dt.Rows[i]["ProductionDate"]) == "")
                        {
                            TxtEntryDt.Text = "";
                        }
                        else
                        {
                            TxtEntryDt.Text = (Convert.ToDateTime(dt.Rows[i]["ProductionDate"]).ToString("dd/MM/yyyy"));
                        }
                        TxtRemarks.Text =  dt.Rows[i]["Remarks"].ToString();
                        TxtLocationCode.Text =  dt.Rows[i]["LocationCode"].ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode",  dt.Rows[i]["LocationCode"].ToString());
                        CmbShift.Text = dt.Rows[i]["Shift"].ToString();
                        CmbProdType.Text = dt.Rows[i]["ProductionType"].ToString();
                        Cmbjobcardtype.Text = dt.Rows[i]["JobcardType"].ToString();
                        TxtMachine.Text = dt.Rows[i]["MachineCode"].ToString();
                        TxtMachineName.Text = dt.Rows[i]["MachineName"].ToString();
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

        private void GrdType_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (Convert.ToString(GrdType.CurrentRow.Cells[0].Value) != "")
                {
                    if (GrdType.CurrentCell.ColumnIndex == 0)
                    {
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        TxtLocationCode.Text = GrdType.CurrentRow.Cells["LocationCode"].Value.ToString();
                        TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        string sp = (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtEntryno.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                        TxtAccYear.Text = sps[1];
                        DisplayHeaderTable("SelectHd", Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                        DisplayDtTable("SelectDt",Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));                 
                        TbCtrlRewProdEnt.SelectedTab = Add;                  
                        SW.SWFormButtonStatus(this, "Update");
                    }
                    else if (GrdType.CurrentCell.ColumnIndex == 1)
                    {                        

                        StrAction = "Delete";

                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string sp =   (Convert.ToString(GrdType.CurrentRow.Cells["ProductionNo"].Value));
                            string[] sps;
                            sps = sp.Split("/".ToCharArray());
                            TxtEntryno.Text = sps[0].Substring(Convert.ToInt32(TxtLocationCode.Text.Length));
                            TxtAccYear.Text = sps[1];
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.NPDPrdEntrySelect("Delete", sp, "", "");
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

                            GrdJobcard.Rows.Clear();
                            ChangeRecord(StrAction);
                            DtData.Rows.Clear();
                            SW.SWCntrlsClear(this);
                            FillGrid();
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

        private void GrdJobcard_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
    }
}
