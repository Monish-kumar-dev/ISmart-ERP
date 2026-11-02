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
    public partial class FrmShearingLayout : Form
    {
        SWOTCommon SW = new SWOTCommon();       
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        decimal componentWeight = 0;
        decimal despatchWeight = 0;       // Boolean CheckFlag = true;
        DataTable DtData1, DtData2, DtPOcheck;//, DtData;
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate5 = new DataTable();
        DataTable Dtcheck = new DataTable();
        DataRow DRow1;
        String PopUp = "";
        bool Flag = true;
        DataRow DRow2;
        Double OldQty = 0;
        double Amtwords = 0.00;
        DataTable DtData5 = new DataTable();
        DataTable DtData6 = new DataTable();
        DataTable DtAllocate6 = new DataTable();
        DataRow DRow5 = null;
        DataRow DRow6 = null;
      //  int IncNo;
        //String Scdc = "Subcontractor DC";
        public FrmShearingLayout(String LayoutNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            CmbStatus.Text = "Pending";
            if (!String.IsNullOrEmpty(LayoutNo))
            {

               
                lblap.Visible = true;
                CmbStatus.Visible = true;
                TbSubDc.TabPages.Remove(Edit);
                StrAction = "Update";
                BtnSubmit.Text = "&Update";

                string sp = Convert.ToString(LayoutNo);
                string[] no = sp.Split('/');
                //TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 8, 8);
                //TxtDesMemoNo.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value);
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                ChkRework.Enabled = false;
                //DisplayHeaderTable1(LayoutNo);
                DisplayHeaderTable(LayoutNo);
                DisplayDtTable(LayoutNo);
                //DisplayIssueTable(LayoutNo, "SelectIssue");
                //DisplayOperationTable(LayoutNo, "SelectOp");
                DisplayInnerTable1(LayoutNo);
                TbSubDc.SelectedTab = Add;
                PopUp = "11";
                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Approved")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Not Approved")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmbStatus.Text == "Pending")
                    {
                        CmbStatus.BackColor = Color.Red;
                    }
                }
            }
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
        public void DisplayHeaderTable1(String LayoutNo)
        {
            try
            {
                DataSet DS = new DataSet();
                //string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value);
                //DS = BL.SelectShearingLayout(LayoutNo, "SelectHD", MdlAuto.StrAccYear, new DataTable());
                if (DS.Tables[0].Rows.Count > 0)
                {
                    //  string[] no = po.Split('/');

                    ChkRework.Enabled = false;
                    //CmbDcType.Enabled = false;

                    // TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 8, 8);
                    //TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();

                    if (Convert.ToString(DS.Tables[0].Rows[0]["Reworks"]) == "1")
                    {
                        ChkRework.Checked = true;
                    }
                    else
                    {
                        ChkRework.Checked = false;
                    }

                    //if (Convert.ToString(DS.Tables[0].Rows[0]["DesMemoDate"]) == "")
                    //{
                    //    //TxtDesMemoDate.Text = "";
                    //}
                    //else
                    //{
                    //    TxtDesMemoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["DesMemoDate"]).ToString("dd/MM/yyyy"));
                    //}
                    //TxtSubConCode.Text = DS.Tables[0].Rows[0]["SubContCode"].ToString();
                    //TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    //TxtVehicleNo.Text = DS.Tables[0].Rows[0]["ScheduleNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ScheduleDate"]) == "")
                    {
                        TxtSchDate.Text = "";
                    }
                    else
                    {
                        TxtSchDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ScheduleDate"]).ToString("dd/MM/yyyy"));
                    }
                    //TxtSCPoNo.Text = DS.Tables[0].Rows[0]["SubContPoNo"].ToString();
                    //TxtLocationCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    //TxtLocationName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text, "", "", "", "");
                    //CmbDcType.Text = DS.Tables[0].Rows[0]["DCType"].ToString();
                    //if (Convert.ToString(DS.Tables[0].Rows[0]["SubContPoDate"]) == "")
                    //{
                    //    TxtSCPoDate.Text = "";
                    //}
                    //else
                    //{
                    //    TxtSCPoDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["SubContPoDate"]).ToString("dd/MM/yyyy"));
                    //}
                    //if (DS.Tables[0].Rows[0]["Reworks"].ToString() == "0")
                    //{
                    //    ChkRework.Checked = true;
                    //}
                    //else
                    //{
                    //    ChkRework.Checked = false;
                    //}
                    txtAmount.Text = DS.Tables[0].Rows[0]["AmountInWords"].ToString();
                    //TxtVehicleNo.Text = DS.Tables[0].Rows[0]["VehicleNo"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
            BtnSubmit.Enabled = false;
            BtnCancel.Enabled = false;

        }  


        private void DisplayInnerTable1(String SCGrnNo)
        {
            //DtData5.Rows.Clear();
            //DtData6.Rows.Clear();
            //DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("ReqQty", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("SLNO", typeof(string)));
            //DtData5.Columns.Add(new DataColumn("RowNo", typeof(string)));

            //DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
            //DtData6.Columns.Add(new DataColumn("PType", typeof(string)));

            //DataTable DS = new DataTable();
            //DS = BL.SelectShearingLayout("", "FillGrid", TxtAccYear.Text);
            //DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt", "", "", "", "", "", "", Dtcheck);
            //int row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    DataRow DRow5 = null;
            //    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    {
            //        DRow5 = DtData5.NewRow();

            //        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
            //        DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
            //        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
            //        DRow5["ReceivedQty"] = DS.Tables[0].Rows[i]["ReceivedQty"].ToString();
            //        DRow5["MaterialCode"] = DS.Tables[0].Rows[i]["MaterialCode"].ToString();
            //        DRow5["MaterialName"] = DS.Tables[0].Rows[i]["MaterialName"].ToString();
            //        DRow5["UOM"] = DS.Tables[0].Rows[i]["UOM"].ToString();
            //        DRow5["ReqQty"] = DS.Tables[0].Rows[i]["ReqQty"].ToString();
            //        DRow5["Length"] = DS.Tables[0].Rows[i]["Length"].ToString();
            //        DRow5["Width"] = DS.Tables[0].Rows[i]["Width"].ToString();
            //        DRow5["Thickness"] = DS.Tables[0].Rows[i]["Thickness"].ToString();
            //        DRow5["Weight"] = DS.Tables[0].Rows[i]["Weight"].ToString();
            //        DRow5["StockType"] = DS.Tables[0].Rows[i]["StockType"].ToString();
            //        DRow5["RowNo"] = DS.Tables[0].Rows[i]["RowNo"].ToString();
            //        DRow5["SLNO"] = DS.Tables[0].Rows[i]["SLNO"].ToString();

            //        DtData5.Rows.Add(DRow5);
            //    }

            //}

            //DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt1", "", "", "", "", "", "", Dtcheck);
            //row = DS.Tables[0].Rows.Count;
            //if (row > 0)
            //{
            //    DataRow DRow5 = null;
            //    for (int i = 0; i < DS.Tables[0].Rows.Count; i++)
            //    {
            //        DRow5 = DtData6.NewRow();

            //        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
            //        DRow5["ItemCode"] = DS.Tables[0].Rows[i]["ItemCode"].ToString();
            //        DRow5["LayoutNo"] = DS.Tables[0].Rows[i]["LayoutNo"].ToString();
            //        DRow5["ScrapItemCode"] = DS.Tables[0].Rows[i]["ScrapItemCode"].ToString();
            //        DRow5["ScrapWeight"] = DS.Tables[0].Rows[i]["ScrapWeight"].ToString();
            //        DRow5["Deviation"] = DS.Tables[0].Rows[i]["Deviation"].ToString();
            //        DRow5["ComponentWeight"] = DS.Tables[0].Rows[i]["ComponentWeight"].ToString();
            //        DRow5["CutBitWeight"] = DS.Tables[0].Rows[i]["CutBitWeight"].ToString();
            //        DRow5["ScrapPer"] = DS.Tables[0].Rows[i]["ScrapPer"].ToString();
            //        DRow5["TotalWeight"] = DS.Tables[0].Rows[i]["TotalWeight"].ToString();
            //        DRow5["PType"] = DS.Tables[0].Rows[i]["PType"].ToString();
            //        DtData6.Rows.Add(DRow5);
            //    }

            //}
        }
        private void FrmShearingLayout_Load(object sender, EventArgs e)
        {
            
        }

        private void FillGrid()
        {
            //GrdFillGrid.Rows.Clear();
            DataTable DS = new DataTable();
            string a = TxtLayoutNoMain.Text + "/" + TxtAccYear.Text;
            DS = BL.SelectShearingLayout("", "FillGrid", TxtAccYear.Text);
           
            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS;
                SW.SWRowHeaderNo(GrdFillGrid);
                //for (int i = 0; i < row; i++)
                //{
                //    GrdFillGrid.Rows.Add();
                //    GrdFillGrid.Rows[i].Cells[0].Value = DS.Rows[i]["LayoutNo"].ToString();
                //    GrdFillGrid.Rows[i].Cells[1].Value = DS.Rows[i]["Description"].ToString();
                   
                //}
            }
            else
            {
                GrdFillGrid.DataSource = DS;
                GrdFillGrid.Refresh();
            }
        }
        private void FillGrid1()
        {
           // GrdFillGrid.Rows.Clear();
            DataTable DS = new DataTable();
            string a = TxtLayoutNoMain.Text + "/" + TxtAccYear.Text;
            DS = BL.SelectShearingLayout(a, "FillGrid1", TxtAccYear.Text);
            //GrdFillGrid.DataSource = DS;
            int row = DS.Rows.Count;
            if (row > 0)
            {
                GrdFillGrid.AutoGenerateColumns = false;
                GrdFillGrid.DataSource = DS;
                SW.SWRowHeaderNo(GrdFillGrid);
                //for (int i = 0; i < row; i++)
                //{
                //    GrdFillGrid.Rows.Add();
                //    GrdFillGrid.Rows[i].Cells[0].Value = DS.Rows[i]["LayoutNo"].ToString();
                //    GrdFillGrid.Rows[i].Cells[1].Value = DS.Rows[i]["Description"].ToString();

                //}
            }
            else
            {
                GrdFillGrid.DataSource = DS;
                GrdFillGrid.Refresh();
            }
            
        }

        private void SubTotal()
        {
            Double _Qty, _Rate, _Amount;
            _Amount = 0; 

            //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            //{
            //    _Qty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
            //    _Rate = Convert.ToDouble(GrdIssue.Rows[i].Cells[8].Value);
            //    _Amount = Convert.ToDouble(_Qty * _Rate);
            //    GrdIssue.Rows[i].Cells[9].Value = Convert.ToDouble(_Amount);
               
            //}
        }
      
        private void FrmSubDc_KeyPress(object sender, KeyPressEventArgs e)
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
                //if (TxtLocationCode.Text != "")
                //{
                   //_intIncNo = SW.SWGetMaxCode("Tbl_ShearingLayoutHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                _intIncNo = SW.SWGetMaxCode("Tbl_ShearingLayoutHd", "IncNo", "", "", "", "");
                    //TxtDesMemoNo.Text = "SDC" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    //TxtDesMemoDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                    TxtLayoutNoMain.Text = _intIncNo.ToString();
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtDesMemoDate.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtDesMemoDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    //TxtDesMemoDate.Enabled = true;
                    //TxtDesMemoDate.ReadOnly = false;
                    //CmbDcType.Enabled = true;
                    //TxtSubConCode.Focus();
                //}
            }
        }

        private void CodeGenNew()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //if (TxtLocationCode.Text != "")
                //{
                //_intIncNo = SW.SWGetMaxCode("Tbl_ShearingLayoutHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                _intIncNo = SW.SWGetMaxCode("Tbl_ShearingLayoutHd", "IncNo", "", "","", "");
                TxtLayoutNoMain.Text = _intIncNo.ToString();
                //    TxtDesMemoNo.Text = "SDC" + Convert.ToString(String.Format("{0:D5}", _intIncNo));
                //}
            }
        }


        private void InsertTable(String Type)
        {
            string Amt;
            Double Amt1 = 0.00;
            if (StrAction == "Save")
            {
                CmbStatus.Text = "Pending";
                CodeGenNew();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            //String com = Convert.ToString(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + '/' + TxtAccYear.Text);
            String com = Convert.ToString(TxtLayoutNoMain.Text + '/' + TxtAccYear.Text);
            DataRow DRow = null;
            //DtData.Columns.Add(new DataColumn("JobCardNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("LayoutNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("POQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(String)));
            DtData.Columns.Add(new DataColumn("PurchaseUom", typeof(String)));
            DtData.Columns.Add(new DataColumn("ConversionQty", typeof(String)));
            //DtData.Columns.Add(new DataColumn("RetItemCode", typeof(String)));
            //DtData.Columns.Add(new DataColumn("RetItemName", typeof(String)));
            //DtData.Columns.Add(new DataColumn("RetQuantity", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemLength", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemWidth", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemThickness", typeof(String)));
            DtData.Columns.Add(new DataColumn("Weight", typeof(String)));
            DtData.Columns.Add(new DataColumn("Density", typeof(String)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));           

            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["LayoutNo"] = Convert.ToString(com);
                //DRow["JobCardNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells["JobcardNo"].Value);
                DRow["ItemCode"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value);
                DRow["ItemName"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemName"].Value);
                //DRow["LayoutNo"] = Convert.ToString(GrdDespatch.Rows[i].Cells["LayoutNo"].Value);
                DRow["POQuantity"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Qty"].Value);
                DRow["UOM"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Uom"].Value);
                DRow["PurchaseUom"] = Convert.ToString(GrdDespatch.Rows[i].Cells["PurchaseUom"].Value);
                DRow["ConversionQty"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ConvertQty"].Value);
                //DRow["RetItemCode"] = Convert.ToString(GrdDespatch.Rows[i].Cells["RetItemCode"].Value);
                //DRow["RetItemName"] = Convert.ToString(GrdDespatch.Rows[i].Cells["RetitemName"].Value);
                //DRow["RetQuantity"] = Convert.ToString(GrdDespatch.Rows[i].Cells["RetQty"].Value);
                DRow["ItemLength"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Length"].Value);
                DRow["ItemWidth"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Width1"].Value);
                DRow["ItemThickness"] = Convert.ToString(GrdDespatch.Rows[i].Cells["ThickNess"].Value);
                DRow["Weight"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Weight"].Value);
                DRow["Density"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Density"].Value);
                DRow["Rate"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Rate"].Value);
                DRow["Remarks"] = Convert.ToString(GrdDespatch.Rows[i].Cells["Remarks"].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            //DtAllocate1 = DtData1;
            //DtAllocate2 = DtData2;
            DtAllocate5 = DtData5;
            DtAllocate6 = DtData6;
            //for (int i = 0; i < DtAllocate1.Rows.Count; i++)
            //{
            //    Amt1 = Amt1 + Convert.ToDouble(DtAllocate1.Rows[i]["Amount"]);
            //}
            //Amt = Amt1.ToString();
            //txtAmount.Text = SW.SWAmtToWord(Amt1.ToString());
            string ReworkVal = "";

            //if (ChkRework.Checked == true)
            //{
            //    ReworkVal = "1";
            //}
            //else
            //{
            //    ReworkVal = "0";
            //}

            //ReworkVal = "0";
            string Shrflag = "";
            if (CmbStatus.Text == "Pending")
            {
                Shrflag = "0";
            }
            else
            {
                Shrflag = "1";
            }
            DtInsert = BL.ShearingLayout(TxtLayoutNoMain.Text, TxtDesc.Text, MdlAuto.StrAccYear, _intIncNo, MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), Type, DtAllocate, DtAllocate5, DtAllocate6, CmbStatus.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("DC No : " + TxtLayoutNoMain.Text + " " + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                //string DcNo = com;
                //string DCType = CmbDcType.Text;
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                //GrdOperation.Rows.Clear();
                DtData5.Rows.Clear();
                DtData6.Rows.Clear();
                //GrdIssue.Rows.Clear();
                GrdDespatch.Rows.Clear();
                SW.SWCntrlsClear(this);
                TxtAccYear.Clear();
                //if (DCType == "Shearing" || DCType == "Warehouse")
                //{
                //    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //    {
                //        FrmRptView frmrep = new FrmRptView("Reports\\ShearingSCDC.rpt", ("({Tbl_SCDcHd.LayoutNo} = '") + DcNo + "')", "Bt", "", "", 0, "");
                //        frmrep.Show();
                //        frmrep.BringToFront();
                //    }
                //}
                //else
                //{
                //    if (MessageBox.Show("Do You Want Print The Details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                //    {
                //        FrmRptView frmrep = new FrmRptView("Reports\\SCDC.rpt", ("({Tbl_SCDcHd.LayoutNo} = '") + DcNo + "')", "Bt", "", "", 0, "");
                //        frmrep.Show();
                //        frmrep.BringToFront();
                //    }
                //}

                SW.SetFunctionalrights("Production", "Shearing Layout");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //FillGrid();
                //CmbDcType.Text = "General";
                //CmbLocationType.Text = "Inhouse Location";
                //TxtLocationCode.Focus();
                //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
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
                    case "ShearingLayout":
                        //SW.SWComSearch("select distinct A.LayoutNo,A.Description from Tbl_ShearingLayoutHd A,Tbl_ShearingLayoutDt B where A.LayoutNo = B.LayoutNo and A.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", "ShearingLayout", "A.LayoutNo", "A.Description", this, "where", "Layout No", "Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        SW.SWComSearch("select distinct A.LayoutNo,A.Description from Tbl_ShearingLayoutHd A,Tbl_ShearingLayoutDt B where A.LayoutNo = B.LayoutNo", "ShearingLayout", "A.LayoutNo", "A.Description", this, "where", "Layout No", "Description", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");

                       break;

                    //case "SubContractor":
                    //    if (CmbDcType.Text != "Shearing")
                    //    {
                    //        SW.SWComSearch("select distinct a.SCCode,b.CustomerName from Tbl_SCPOHd a,ViwAllVendors b where a.ScCode=b.CustomerCode and a.LocationCode='" + TxtLocationCode.Text + "'", "SubContractor", "a.SCCode", "b.CustomerName", this, "Where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else
                    //    {
                    //        SW.SWComSearch("select distinct a.PartyCode,a.PartyName from Tbl_VendorHd a where a.PartyType='SubContractor' and a.PartyCode in (Select PartyCode from Tbl_VendorApproval)", "SubContractor", "a.PartyCode", "a.PartyName", this, "Where", "Party Code", "Party Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    //case "Sch":
                    //    SW.SWComSearch("select ScheduleNo,ScheduleDate,PoNo,PoDate from Tbl_SubConPoSchHd where SubContractCode='" + TxtSubConCode.Text + "' and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "Sch", "ScheduleNo", "PODate", this, "where", "Schedule No", "Schedule Date", "Desc", "PoNo", "SubContractor PO No", "PoDate", "SubContractor PO Date", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    //case "SCPo":

                    //    SW.SWComSearch("select distinct a.PONo,a.PODt,a.ItemCode,a.ItemName,b.CustomerPartNo from ViwScDcPnd a ,Tbl_ItemHd  b where a.ItemCode=b.ItemCode and  a.SCCode='" + TxtSubConCode.Text + "' and a.LocationCode='"+ TxtLocationCode.Text +"'  and right(a.Pono,9) ='"+ MdlAuto.StrAccYear +"'    ", "SCPo", "a.PONo", "a.PODt", this, "where", "SubContractor PO No", "SubContractor PO Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                    //    break;

                    //case "JobCard":
                    //    if (CmbDcType.Text == "Subcontractor Item")
                    //    {
                    //        SW.SWComSearch("select distinct a.JobCardNo,a.ProdCode,a.ProdName,a.Uom,b.CustomerPartNo from  ViwSCDcReworkPnd a  left join Tbl_ItemHd b on a.ProdCode=b.itemCode   where  a.SCCode='" + TxtSubConCode.Text + "'  and a.LocationCode='" + TxtLocationCode.Text + "' ", "JobCard", "a.JobCardNo", "a.ProdCode", this, "where", "JobCard No", "Item Code", "Desc", "a.ProdName", "Item Name", "a.Uom", "Uom", "b.CustomerPartNo", "CustomerPartNo", "", "", "", "", "", 0, "");
                    //    }
                    //    else
                    //    {
                    //        /// string sql = "select * from (select distinct a.JobCardNo,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo from ViwJCDCPending A,ViwItemAllDetails b ,(select  b.ItemCode  from Tbl_SCPOHd a,Tbl_ScPoDt  b where a.PoNo=b.PONo and a.SCCode='" + TxtSubConCode.Text + "' and  a.PoNo='" + TxtSCPoNo.Text + "') as c where  a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.LocationCode='" + TxtLocationCode.Text + "' )as a";
                    //        string sql = "";
                    //        if (CmbLocationType.Text == "Branch Location")
                    //        {
                    //            sql = "select * from (select distinct a.JobCardNo,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo from ViwJCDCPending A,Tbl_ItemHd b ,(select  b.ItemCode  from Tbl_SCPOHd a,Tbl_ScPoDt  b where a.PoNo=b.PONo and a.SCCode='" + TxtSubConCode.Text + "' and  a.PoNo='" + TxtSCPoNo.Text + "') as c where  a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.LocationCode != '" + TxtLocationCode.Text + "' )as a";
                    //        }
                    //        else
                    //        {
                    //            ///  sql = "select * from (select distinct a.JobCardNo,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo from ViwJCDCPending A,Tbl_ItemHd b ,(select  b.ItemCode  from Tbl_SCPOHd a,Tbl_ScPoDt  b where a.PoNo=b.PONo and a.SCCode='" + TxtSubConCode.Text + "' and  a.PoNo='" + TxtSCPoNo.Text + "') as c where  a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.LocationCode='" + TxtLocationCode.Text + "' )as a";
                    //            sql = "select * from (select distinct a.JobCardNo,a.ItemCode,b.ItemName,b.Uom,b.CustomerPartNo from ViwJCDCPending A join Tbl_ItemHd b  on  a.ItemCode=b.ItemCode inner join  (select  b.ItemCode  from Tbl_SCPOHd a,Tbl_ScPoDt  b where a.PoNo=b.PONo and a.SCCode='" + TxtSubConCode.Text + "' and  a.PoNo='" + TxtSCPoNo.Text + "') as c on   a.ItemCode=b.ItemCode and a.ItemCode=c.ItemCode and b.ItemCode=c.ItemCode and a.LocationCode='" + TxtLocationCode.Text + "' )as a";

                    //        }
                    //        SW.SWComSearch(sql, "JobCard", "a.JobCardNo", "a.ItemCode", this, "", "JobCard No", "Item Code", "Desc", "a.ItemName", "Item Name", "a.Uom", "Uom", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    //case "IssueItem":

                    //    if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Subcontractor Item")
                    //    {
                    //        SW.SWComSearch("select distinct a.ProdCode,a.ProdName,a.ReWorkQty from  ViwSCDcReworkPnd a where  a.LocationCode='"+ TxtLocationCode.Text+"' and  a.SCCode='" + TxtSubConCode.Text + "' and  a.ProdCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and a.JobCardNo='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) + "'", "IssueItem", "a.ProdCode", "a.ProdName", this, "where", "Item Code", "Item Name", "Desc", "a.ReworkQty", "Pending Qty", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                    //    {
                    //        //SW.SWComSearch("select Distinct a.RetItemCode,a.RetItemName,b.PendingQty from Tbl_FlowProcessDt a,ViwJCDCPending b where  a.ItemCode=b.ItemCode and a.Status='SemiFinished'  and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and b.LocationCode='"+ TxtLocationCode.Text+"'  and b.JobCardNo='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) + "' and  a.Opno in(select OpNo-10 from Tbl_FlowProcessDt where   ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and   Location in('Both','SubContractor')) ", "IssueItem", "a.RetItemCode", "a.RetItemName", this, "where", "Issue ItemCode", "Issue ItemName", "Desc", "b.PendingQty", "Pending Qty", "", "", "", "", "", "", "", "", "", 0, "");
                    //        if (CmbLocationType.Text == "Branch Location")
                    //        {
                    //            SW.SWComSearch("select Distinct a.RetItemCode,a.RetItemName,b.PendingQty from Tbl_FlowProcessDt a,ViwJCDCPending b where  a.ItemCode=b.ItemCode and a.Status='SemiFinished'  and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and b.LocationCode != '" + TxtLocationCode.Text + "'  and b.JobCardNo='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) + "' and  a.Opno in(select OpNo-10 from Tbl_FlowProcessDt where   ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and   Location in('Both','SubContractor')) ", "IssueItem", "a.RetItemCode", "a.RetItemName", this, "where", "Issue ItemCode", "Issue ItemName", "Desc", "b.PendingQty", "Pending Qty", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                    //        else
                    //        {
                    //            SW.SWComSearch("select Distinct a.RetItemCode,a.RetItemName,b.PendingQty from Tbl_FlowProcessDt a,ViwJCDCPending b where  a.ItemCode=b.ItemCode and a.Status='SemiFinished'  and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and b.LocationCode='" + TxtLocationCode.Text + "'  and b.JobCardNo='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) + "' and  a.Opno in(select OpNo-10 from Tbl_FlowProcessDt where   ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and   Location in('Both','SubContractor')) ", "IssueItem", "a.RetItemCode", "a.RetItemName", this, "where", "Issue ItemCode", "Issue ItemName", "Desc", "b.PendingQty", "Pending Qty", "", "", "", "", "", "", "", "", "", 0, "");
                    //        }
                        
                    //    }
                    //    else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Material")
                    //    {
                    //        SW.SWComSearch("select distinct a.MaterialCode,c.ItemName,a.Quantity,b.PendingQty  from Tbl_BOMDt a,ViwJCDCPending b,Tbl_ItemHd c where a.PartCode=b.ItemCode  and a.MaterialCode=c.ItemCode and b.LocationCode='"+ TxtLocationCode.Text+"'  and a.PartCode in (select ItemCode from Tbl_FlowProcessDt where OpNo='10' and (Location='SubContractor' or Location='Both')) and  b.JobCardno='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[0].Value) + "'  and  a.PartCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "'", "IssueItem", "a.MaterialCode", "c.ItemName", this, "where", "Issue Code", "Issue Name", "Desc", "a.Quantity", "Norms", "b.PendingQty", "Pending Qty", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;



                    //case "Operation":
                    //    if (CmbDcType.Text == "Subcontractor Item")
                    //    {
                    //        //SW.SWComSearch("select a.OpCode,b.OperationName,1 as Rate from Tbl_FlowProcessDt a,Tbl_Operation b where a.OpCode=b.OperationCode and a.Location='SubContractor' and a.ItemCode='" + TxtOpPartNo.Text + "'", "Operation", "a.OpCode", "b.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "1", "Rate", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else
                    //    {
                    //        //SW.SWComSearch("select distinct a.OperationCode,b.OperationName,a.Rate from Tbl_SCPoOp a,Tbl_Operation b where a.OperationCode = b.OperationCode and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' ", "Operation", "OperationCode", "OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "Rate", "Rate", "", "", "", "", "", "", "", "", "", 0, "");
                    //        SW.SWComSearch("Select distinct a.OperationCode,a.OperationName,a.Rate  from ViwScpoamd a where a.SCCode='" + TxtSubConCode.Text + "' and a.ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' and PoNo='" + TxtSCPoNo.Text + "'", "Operation", "a.OperationCode", "a.OperationName", this, "where", "Operation Code", "Operation Name", "Desc", "a.Rate", "Rate", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;


                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Item":
                        SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.Qty,a.UOM,b.CustomerPartNo from  ViwSCDCPnd a  left join Tbl_ItemHd b on a.ItemCode=b.ItemCode ", "Item", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.Qty", "Qty", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                        break;

                    case "RetItem":
                        SW.SWComSearch("select distinct ItemCode,ItemName,CustomerPartNo from Tbl_ItemHd where Maingroup='CM' and ItemCode='" + Convert.ToString(GrdDespatch.CurrentRow.Cells[1].Value) + "' ", "RetItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Asc", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "IssItem":
                    //    //SW.SWComSearch("select distinct ItemCode,ItemName,UOM from Tbl_SCPODt where ItemCode='"+TxtIssPartCode.Text+"'", "IssItem", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Asc", "UOM", "UOM", "", "", "", "", "", "", "", "", "", 0, "");
                    //    SW.SWComSearch("select distinct b.GrdItemCode,a.ItemName,a.UOM,a.CustomerPartNo from Tbl_ItemHd a,Tbl_BomDt b where a.ItemCode=b.GrdItemCode and  b.ItemCode='" + TxtIssPartCode.Text + "' ", "IssItem", "b.GrdItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "", "a.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", 0, "");
                    //    break;

                    //case "SSCName":
                    //    if (string.IsNullOrEmpty(TxtSDesMemoNo.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.LayoutNo = B.LayoutNo and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (!string.IsNullOrEmpty(TxtSDesMemoNo.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.LayoutNo = B.LayoutNo and A.LayoutNo = '" + TxtSDesMemoNo.Text + "' and B.JobCardNo = '" + TxtSJobCard.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (!string.IsNullOrEmpty(TxtSDesMemoNo.Text) && string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.LayoutNo = B.LayoutNo and A.LayoutNo = '" + TxtSDesMemoNo.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (string.IsNullOrEmpty(TxtSDesMemoNo.Text) && !string.IsNullOrEmpty(TxtSJobCard.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT A.SubContCode,A.SubContName FROM Tbl_SCDcHd A,Tbl_SCDcDt B where A.LayoutNo = B.LayoutNo and B.JobCardNo = '" + TxtSJobCard.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SSCName", "A.SubContCode", "A.SubContName", this, "where", "SubContractor Code", "SubContractor Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "SLocation":
                        SW.SWComSearch("SELECT DISTINCT A.LocationCode,B.LocationName FROM Tbl_SCDcHd A,Tbl_Location B where A.LocationCode = B.LocationCode", "SLocation", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "SJobCard":
                    //    if (string.IsNullOrEmpty(TxtSDesMemoNo.Text) && string.IsNullOrEmpty(TxtSSCCode.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_SCDcHd A inner join Tbl_SCDcDt B on  A.LayoutNo = B.LayoutNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode  where  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (!string.IsNullOrEmpty(TxtSDesMemoNo.Text) && !string.IsNullOrEmpty(TxtSSCCode.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_SCDcHd A inner join Tbl_SCDcDt B on  A.LayoutNo = B.LayoutNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode where A.SubContCode = '" + TxtSSCCode.Text + "' and A.LayoutNo = '" + TxtSDesMemoNo.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (!string.IsNullOrEmpty(TxtSDesMemoNo.Text) && string.IsNullOrEmpty(TxtSSCCode.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_SCDcHd A inner join Tbl_SCDcDt B on  A.LayoutNo = B.LayoutNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode  where A.LayoutNo = '" + TxtSDesMemoNo.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    else if (string.IsNullOrEmpty(TxtSDesMemoNo.Text) && !string.IsNullOrEmpty(TxtSSCCode.Text))
                    //    {
                    //        SW.SWComSearch("SELECT DISTINCT B.JobCardNo,B.ItemCode,B.ItemName,c.CustomerPartNo FROM Tbl_SCDcHd A inner join Tbl_SCDcDt B on  A.LayoutNo = B.LayoutNo left join Tbl_ItemHd c on b.ItemCode=c.itemCode  where A.SubContCode = '" + TxtSSCCode.Text + "' and  A.LocationCode = '" + TxtSLocCode.Text + "' and A.DesMemoDate Between  Convert(datetime,'" + TxtFrom.Text + "',103) and Convert(datetime,'" + TxtTo.Text + "',103)", "SJobCard", "B.JobCardNo", "B.ItemCode", this, "where", "JobCard No", "Item Code", "Asc", "B.ItemName", "Item Name", "c.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                    //    }
                    //    break;

                    case "Sheet":
                        //if (CmbDcType.Text == "Shearing")
                        //{
                            SW.SWComSearch("select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup='RM'", "Sheet", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "Sp7", "Length", "Sp4", "Width", "Sp1", "Thickness", "CustomerPartNo", "Customer Part No", "", 0, "");
                        //}
                        //else if (CmbDcType.Text == "Warehouse")
                        //{
                        //    SW.SWComSearch("select distinct ItemCode,ItemName,UOM,Sp7,Sp4,Sp1,CustomerPartNo from Tbl_ItemHd where ItemCode in (Select ItemCode from Tbl_ItemApproval) and MainGroup<>'FG '", "Sheet", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "Sp7", "Length", "Sp4", "Width", "Sp1", "Thickness", "CustomerPartNo", "Customer Part No", "", 0, "");
                        //}
                        break;
                    case "InnerItem":
                        // SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd ", "InnerItem", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) != "Component")
                        {
                            SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd a,(select Standard,Grade from Tbl_ItemHd where ItemCode='" + TxtShearingItemCode.Text + "') as b where a.Standard=b.Standard and a.grade=b.Grade", "InnerItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            //SW.SWComSearch("select distinct a.ItemCode,a.ItemName,a.UOM,b.CustomerPartNo from  ViwSCDCPnd a  left join Tbl_ItemHd b on a.ItemCode=b.ItemCode ", "InnerItem", "a.ItemCode", "a.ItemName", this, "where", "Item Code", "Item Name", "Asc", "a.UOM", "UOM", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", "", "", 0, "");
                            SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd a,(select Standard,Grade from Tbl_ItemHd where ItemCode='" + TxtShearingItemCode.Text + "') as b where a.Standard=b.Standard and a.grade=b.Grade", "InnerItem", "ItemCode", "ItemName", this, "where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                 
                        }
                      
                        
                       break;
                    //case "InnerPo":
                    //   SW.SWComSearch("select distinct a.PONo,a.PODt,a.ItemCode,a.ItemName,b.CustomerPartNo from ViwScDcPnd a ,Tbl_ItemHd  b where a.ItemCode=b.ItemCode and  a.SCCode='" + TxtSubConCode.Text + "' and a.LocationCode='" + TxtLocationCode.Text + "'  and right(a.Pono,9) ='" + MdlAuto.StrAccYear + "' and a.Itemcode='" + Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) + "'    ", "InnerPo", "a.PONo", "a.PODt", this, "where", "SubContractor PO No", "SubContractor PO Date", "Desc", "a.ItemCode", "Item Code", "a.ItemName", "Item Name", "b.CustomerPartNo", "Customer PartNo", "", "", "", "", "", 0, "");
                    //   break;

                    case "ScrapCode":
                       if (MdlAuto.CompanyName != "Good Rich Gasket Pvt.Ltd.")
                       {
                           SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' ", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                       }
                       else
                       {
                           SW.SWComSearch("select ItemCode,ItemName,UOM,CustomerPartNo from Tbl_ItemHd where Category='Scrap' AND Standard='" + TxtStandard.Text + "'  AND Grade='" + txtGrade.Text + "'", "ScrapCode", "ItemCode", "ItemName", this, "Where", "Item Code", "Item Name", "Desc", "UOM", "UOM", "CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
                       }
                        break;
                    case "InnerItemFG":
                        SW.SWComSearch("select distinct  a.RetItemCode,a.RetItemName,b.UOM,b.CustomerPartNo from tbl_Flowprocessdt A,Tbl_ItemHd b where a.Itemcode=b.ItemCode", "InnerItemFG", "a.RetItemCode", "a.RetItemName", this, "Where", "Item Code", "Item Name", "Desc", "b.UOM", "UOM", "b.CustomerPartNo", "Customer Part No", "", "", "", "", "", "", "", 0, "");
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
                    case "ShearingLayout":
                        TxtSDesMemoNo.Text = FrmView.listvar;
                        break;

                    case "ScrapCode":
                        TxtScrapCode.Text = FrmView.listvar;
                        TxtScrapItemName.Text = FrmView.ListSubVar;
                        break;

                    case "Location":
                        //TxtLocationCode.Text = FrmView.listvar;
                        //TxtLocationName.Text = FrmView.ListSubVar;
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        //GrdOperation.Rows.Clear();
                        //GrdIssue.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        //TxtSubConCode.Focus();
                        //TxtSubConCode.Text = "";
                        //TxtSubConName.Text = "";
                        //TxtSCPoNo.Text = "";
                        //TxtSCPoDate.Text = "";
                        break;

                    //case "SLocation":
                    //    //TxtSLocCode.Text = FrmView.listvar;
                    //    //TxtSLocName.Text = FrmView.ListSubVar;
                       
                    //    break;

                    //case "SSCName":
                    //    TxtSSCCode.Text = FrmView.listvar;
                    //    TxtSSCName.Text = FrmView.ListSubVar;
                    //    break;

                    //case "SJobCard":
                    //    TxtSJobCard.Text = FrmView.listvar;
                    //    break;

                    case "SubContractor":
                        //TxtVehicleNo.Clear();
                        TxtSchDate.Clear();
                        GrdDespatch.Rows.Clear();
                        //TxtSubConCode.Text = FrmView.listvar;
                        //TxtSubConName.Text = FrmView.ListSubVar;
                        //CmbLocationType.Text = "Inhouse Location";
                        break;

                    case "Sch":
                        //TxtVehicleNo.Text = FrmView.listvar;
                        TxtSchDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        //TxtSCPoNo.Text = FrmView.ListSubVar1;
                        //TxtSCPoDate.Text = Convert.ToDateTime(FrmView.ListSubVar2).ToString("dd/MM/yyyy");
                        GrdDespatch.Focus();
                        break;

                    case "SCPo":
                        //if (CmbDcType.Text == "WithOut JobCard")
                        //{
                        //    TxtSCPoNo.Text = FrmView.listvar;
                        //    TxtSCPoDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                           
                        //}
                        //else
                        //{
                        //    TxtSCPoNo.Text = FrmView.listvar;
                        //    TxtSCPoDate.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        //    GrdDespatch.Focus();
                        //}

                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        //GrdOperation.Rows.Clear();
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                        //GrdIssue.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        break;

                    case "JobCard":
                        int RowCount = GrdDespatch.RowCount;
                         
                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 0))
                            {
                                RowCount = GrdDespatch.RowCount;
                                GrdDespatch.Rows.Add();
                                GrdDespatch.Rows[RowCount - 1].Cells["JobcardNo"].Value = FrmView.listvar;
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmView.ListSubVar;
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = FrmView.ListSubVar1;
                                GrdDespatch.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar3;
                                GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar2;
                                GrdDespatch.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.ListSubVar);
                         
                            }
                            else
                            {
                                MessageBox.Show("JobCard No Already Exists", SW.strCompanyName);
                            }
                        }

                        //DataTable Dt2 = BL.SelectSCDc("", "JCPendingDetails", TxtLocationCode.Text, TxtSubConCode.Text, FrmView.listvar, "", "", "", Dtcheck);
                        //if (Dt2.Rows.Count > 0)
                        //{
                        //    PopUp PP = new PopUp();
                        //    PP.Data(Dt2, this, "Subcontractor DC",null);
                        //    PP.Text = "JobCard Pending Details";
                        //    PP.ShowDialog();
                        //}



                        break;

                    case "Item":
                        //if (CmbDcType.Text == "WithOut JobCard")
                        //{
                            RowCount = GrdDespatch.RowCount;
                            if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 1))
                                {
                                    RowCount = GrdDespatch.RowCount;
                                    GrdDespatch.Rows.Add();
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmView.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Value = FrmView.ListSubVar1;
                                    GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar2;
                                    GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["RetItemCode"].Value = FrmView.listvar;
                                    GrdDespatch.Rows[RowCount - 1].Cells["RetitemName"].Value = SW.SWGet_Name("ItemName", "ViwItemDetails", "ItemCode", FrmView.listvar);
                                    GrdDespatch.Rows[RowCount - 1].Cells["ConvertQty"].Selected = true;
                                    GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells["ConvertQty"];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                                }
                            }
                             
                        //}
                        break;

                    case "RetItem":
                        //if (CmbDcType.Text == "WithOut JobCard")
                        //{
                            if (!String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value)) || !String.IsNullOrEmpty(Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)))
                            {
                                if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 8))
                                {
                                    GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = FrmView.listvar;
                                    GrdDespatch.CurrentRow.Cells["RetitemName"].Value = FrmView.ListSubVar;
                                    GrdDespatch.CurrentRow.Cells["RetQty"].Selected = true;
                                    GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["RetQty"];
                                }
                                else
                                {
                                    MessageBox.Show("Item Code Is Already Exists", SW.strCompanyName);
                                }
                            }
                        //}
                        break;

                    //case "IssueItem":
                    //    String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                    //    String[] sps1;
                    //    sps1 = sp1.Split("-".ToCharArray());
                    //    if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Semi Finished")
                    //    {
                    //        Double OpNo = 0;
                    //        OpNo = Convert.ToDouble(SW.SWGetTblFld("OpNo", "Tbl_FlowProcessDt", "ItemCode", sp1, "RetItemCode", FrmView.listvar, "", ""));
                    //        RowCount = GrdIssue.RowCount;
                    //        if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                    //        {
                    //            //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", ""), 1))

                    //            if (SW.SWGridCheckReapted(GrdIssue,FrmView.listvar,1))
                    //            {
                    //                RowCount = GrdIssue.RowCount;
                    //                GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;    // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", "");
                    //                GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar; // SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "PartCode", sps1[0], "OpNo", (OpNo - 10).ToString(), "", "");
                    //                GrdIssue.Rows[RowCount - 1].Cells[3].Value = "1";
                    //                GrdIssue.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar1;
                    //                GrdIssue.Rows[RowCount - 1].Cells[7].Value = "NOS";
                    //                GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                    //                GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                    //            }
                    //            else
                    //            {
                    //                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                    //            }
                    //        }
                    //        else
                    //        {
                    //            //if (SW.SWGridCheckReapted(GrdIssue, SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpNo", (OpNo - 10).ToString(), "", ""), 1))
                    //            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                    //            {
                    //                GrdIssue.CurrentRow.Cells[1].Value = FrmView.listvar; // SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                    //                GrdIssue.CurrentRow.Cells[2].Value = FrmView.ListSubVar; // SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "PartCode", sp1, "OpNo", (OpNo - 10).ToString(), "", "");
                    //                GrdIssue.CurrentRow.Cells[3].Value = "1";
                    //                GrdIssue.CurrentRow.Cells[5].Value = FrmView.ListSubVar1;
                    //                GrdIssue.CurrentRow.Cells[7].Value = "NOS";
                    //                GrdIssue.CurrentRow.Cells[6].Selected = true;
                    //                GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];
                    //            }
                    //            else
                    //            {
                    //                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                    //            }
                    //        }
                    //    }
                    //    else if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "Material")
                    //    {
                    //        RowCount = GrdIssue.RowCount;
                    //        if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                    //        {
                    //            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                    //            {
                    //                RowCount = GrdIssue.RowCount;
                    //                GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                    //                GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                    //                GrdIssue.Rows[RowCount - 1].Cells[3].Value = FrmView.ListSubVar1;
                    //                GrdIssue.Rows[RowCount - 1].Cells[5].Value = FrmView.ListSubVar2;
                    //                GrdIssue.Rows[RowCount - 1].Cells[7].Value = SW.SWGet_Name("Uom","ViwItemAllDetails","ItemCode", FrmView.listvar);
                    //                GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                    //                GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                    //            }
                    //            else
                    //            {
                    //                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                    //            }
                    //        }
                    //        else
                    //        {
                    //            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                    //            {
                    //                GrdIssue.CurrentRow.Cells[1].Value = FrmView.listvar;
                    //                GrdIssue.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                    //                GrdIssue.CurrentRow.Cells[3].Value = FrmView.ListSubVar1;
                    //                GrdIssue.CurrentRow.Cells[5].Value = FrmView.ListSubVar2;
                    //                GrdIssue.CurrentRow.Cells[7].Value = SW.SWGet_Name("Uom", "ViwItemAllDetails", "ItemCode", FrmView.listvar);
                    //                GrdIssue.CurrentRow.Cells[6].Selected = true;
                    //                GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];
                    //            }
                    //            else
                    //            {
                    //                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                    //            }
                    //        }

                          

                    //    }
                    //    break;

                    //case "IssItem":
                    //    if (CmbDcType.Text == "WithOut JobCard")
                    //    {
                    //        RowCount = GrdIssue.RowCount;
                    //        if ((GrdIssue.CurrentCell.RowIndex + 1) == RowCount)
                    //        {
                    //            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                    //            {
                    //                RowCount = GrdIssue.RowCount;
                    //                GrdIssue.Rows[RowCount - 1].Cells[1].Value = FrmView.listvar;
                    //                GrdIssue.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar;
                    //                GrdIssue.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar1;
                                   
                    //                GrdIssue.Rows[RowCount - 1].Cells[6].Selected = true;
                    //                GrdIssue.CurrentCell = GrdIssue.Rows[RowCount - 1].Cells[6];
                    //            }
                    //            else
                    //            {
                    //                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                    //            }
                    //        }
                    //        else
                    //        {
                    //            if (SW.SWGridCheckReapted(GrdIssue, FrmView.listvar, 1))
                    //            {
                    //                GrdIssue.CurrentRow.Cells[1].Value = FrmView.listvar;
                    //                GrdIssue.CurrentRow.Cells[2].Value = FrmView.ListSubVar;
                    //                GrdIssue.CurrentRow.Cells[7].Value = FrmView.ListSubVar1;
                    //                GrdIssue.CurrentRow.Cells[6].Selected = true;
                    //                GrdIssue.CurrentCell = GrdIssue.CurrentRow.Cells[6];
                    //            }
                    //            else
                    //            {
                    //                MessageBox.Show("Issue Code Already Exists", SW.strCompanyName);
                    //            }
                    //        }
                    //    }
                    //    break;

                    //case "Operation":
                    //    RowCount = GrdOperation.RowCount;
                    //    if ((GrdOperation.CurrentCell.RowIndex + 1) == RowCount)
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdOperation, FrmView.listvar, 0))
                    //        {
                    //            RowCount = GrdOperation.RowCount;
                    //            GrdOperation.Rows.Add();
                    //            GrdOperation.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                    //            GrdOperation.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                    //            GrdOperation.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                    //            GrdOperation.Rows[RowCount].Cells[0].Selected = true;
                    //            GrdOperation.CurrentCell = GrdOperation.Rows[RowCount].Cells[0];
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                    //        }
                    //    }
                    //    else
                    //    {
                    //        if (SW.SWGridCheckReapted(GrdOperation, FrmView.listvar, 0))
                    //        {
                    //            GrdOperation.CurrentRow.Cells[0].Value = FrmView.listvar;
                    //            GrdOperation.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                    //            GrdOperation.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                    //            GrdOperation.CurrentRow.Cells[0].Selected = true;
                    //            GrdOperation.CurrentCell = GrdOperation.CurrentRow.Cells[0];
                    //        }
                    //        else
                    //        {
                    //            MessageBox.Show("Operation Code Already Exists", SW.strCompanyName);
                    //        }
                    //    }
                    //    break;

                    case "Sheet":
                        RowCount = GrdDespatch.RowCount;
                        if ((GrdDespatch.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            //if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 1))
                            //{
                                RowCount = GrdDespatch.RowCount;
                                GrdDespatch.Rows.Add();
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemCode"].Value = FrmView.listvar;
                                GrdDespatch.Rows[RowCount - 1].Cells["ItemName"].Value = FrmView.ListSubVar;
                                GrdDespatch.Rows[RowCount - 1].Cells["CustPartNo"].Value = FrmView.ListSubVar5;
                                GrdDespatch.Rows[RowCount - 1].Cells["Uom"].Value = FrmView.ListSubVar1;
                                GrdDespatch.Rows[RowCount - 1].Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdDespatch.Rows[RowCount - 1].Cells["Length"].Value = FrmView.ListSubVar2;
                                GrdDespatch.Rows[RowCount - 1].Cells["Width1"].Value = FrmView.ListSubVar3;
                                GrdDespatch.Rows[RowCount - 1].Cells["ThickNess"].Value = FrmView.ListSubVar4;
                                GrdDespatch.Rows[RowCount - 1].Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdDespatch.Rows[RowCount - 1].Cells["Density"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["Length"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["Width1"].Value), Convert.ToString(GrdDespatch.Rows[RowCount - 1].Cells["ThickNess"].Value), out Weight);
                                GrdDespatch.Rows[RowCount - 1].Cells["Weight"].Value = Weight;
                                GrdDespatch.Rows[RowCount - 1].Cells["Qty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.Rows[RowCount - 1].Cells["Qty"];
                                GrdDespatch.Rows[RowCount - 1].Cells["LayoutNo"].Value = "";
                            //}
                            //else
                            //{
                            //    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            //}
                        }
                        else
                        {
                            //if (SW.SWGridCheckReapted(GrdDespatch, FrmView.listvar, 1))
                            //{
                                GrdDespatch.CurrentRow.Cells["ItemCode"].Value = FrmView.listvar;
                                GrdDespatch.CurrentRow.Cells["ItemName"].Value = FrmView.ListSubVar;
                                GrdDespatch.CurrentRow.Cells["CustPartNo"].Value = FrmView.ListSubVar5;
                                GrdDespatch.CurrentRow.Cells["Uom"].Value = FrmView.ListSubVar1;
                                GrdDespatch.CurrentRow.Cells["PurchaseUom"].Value = SW.SWGet_Name("PurchaseUom", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdDespatch.CurrentRow.Cells["Length"].Value = FrmView.ListSubVar2;
                                GrdDespatch.CurrentRow.Cells["Width1"].Value = FrmView.ListSubVar3;
                                GrdDespatch.CurrentRow.Cells["ThickNess"].Value = FrmView.ListSubVar4;
                                GrdDespatch.CurrentRow.Cells["Density"].Value = SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", FrmView.listvar);

                                double Weight = 0.00;
                                SW.MaterialWeightCalculation(FrmView.listvar, Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Density"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["Length"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["Width1"].Value), Convert.ToString(GrdDespatch.CurrentRow.Cells["ThickNess"].Value), out Weight);
                                GrdDespatch.CurrentRow.Cells["Weight"].Value = Weight;
                                GrdDespatch.CurrentRow.Cells["Qty"].Selected = true;
                                GrdDespatch.CurrentCell = GrdDespatch.CurrentRow.Cells["Qty"];
                                GrdDespatch.CurrentRow.Cells["LayoutNo"].Value = "";
                            //}
                            //else
                            //{
                            //    MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                            //}
                        }
                        break;
                    case "InnerItem":
                        int RowCount1 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount1)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 1))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmView.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmView.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = FrmView.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                //GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true; 
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 1))
                            {
                                string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                if (Convert.ToString(BomPart) != "")
                                {
                                    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                    return;
                                }
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmView.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmView.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = FrmView.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", FrmView.listvar);
                               // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                    break;
                    case "InnerPo":
                    int RowCount7 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount7)
                        {
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerPo"].Value = FrmView.listvar;
                         }
                        else
                        {
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerPo"].Value = FrmView.listvar;                            
                        }
                    break;
                    case "InnerItemFG":
                        int RowCount2 = GrdIssueItem.RowCount;
                        if ((GrdIssueItem.CurrentCell.RowIndex + 1) == RowCount2)
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmView.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemCode"].Value = FrmView.listvar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerItemName"].Value = FrmView.ListSubVar;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerUom"].Value = FrmView.ListSubVar1;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                               // GrdIssueItem.Rows[RowCount - 1].Cells["InnerType"].Value = "Component";
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.Rows[RowCount - 1].Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReapted(GrdIssueItem, FrmView.listvar, 1))
                            {
                                //string BomPart = SW.SWGet_Name("PartCode", "Tbl_BomHd", "PartCode", FrmView.listvar);
                                //if (Convert.ToString(BomPart) != "")
                                //{
                                //    MessageBox.Show("This item have bom,please update", SW.strCompanyName);
                                //    return;
                                //}
                                string MainPart = SW.SWGet_Name("Itemcode", "Tbl_FlowProcessDt", "RetItemCode", FrmView.listvar);
                                RowCount = GrdIssueItem.RowCount;
                                GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value = FrmView.listvar;
                                GrdIssueItem.CurrentRow.Cells["InnerItemName"].Value = FrmView.ListSubVar;
                                GrdIssueItem.CurrentRow.Cells["InnerUom"].Value = FrmView.ListSubVar1;
                                GrdIssueItem.CurrentRow.Cells["InnerLength"].Value = SW.SWGet_Name("Sp7", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value = SW.SWGet_Name("Sp4", "Tbl_ItemHd", "ItemCode", MainPart);
                                GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value = SW.SWGet_Name("Sp1", "Tbl_ItemHd", "ItemCode", MainPart);
                               // GrdIssueItem.CurrentRow.Cells["InnerType"].Value = "Component";
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = 0.00;
                                GrdIssueItem.CurrentRow.Cells["InnerQty"].Selected = true;
                                GrdIssueItem.CurrentCell = GrdIssueItem.CurrentRow.Cells["InnerQty"];
                            }
                            else
                            {
                                MessageBox.Show("Item Code Already Exist", SW.strCompanyName);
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
        
        public void DisplayHeaderTable(String LayoutNo)
        {
            try
            {
                DataTable DS = new DataTable();
                //string po = Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value);
                DS = BL.SelectShearingLayout(LayoutNo, "SelectHD", TxtAccYear.Text);
               
                if(DS.Rows.Count > 0)
                {
                     TxtAccYear.Text = DS.Rows[0]["AccYear"].ToString();
                     string sp = DS.Rows[0]["LayoutNo"].ToString();
                     string[] no = sp.Split('/');
                     //TxtAccYear.Text = no[0];
                     //TxtLayoutNoMain.Text = DS.Rows[0]["LayoutNo"].ToString();
                     TxtLayoutNoMain.Text = no[0];
                     TxtDesc.Text = DS.Rows[0]["Description"].ToString();
                    //TxtSubConName.Text = DS.Tables[0].Rows[0]["SubContName"].ToString();
                    //TxtVehicleNo.Text = DS.Tables[0].Rows[0]["ScheduleNo"].ToString();
                    
                    //txtAmount.Text = DS.Rows[0]["AmountInWords"].ToString();
                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        public void DisplayDtTable(String LayoutNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.SelectShearingLayout(LayoutNo, "SelectDt", TxtAccYear.Text);
                //DS = BL.SelectSCDcDS(LayoutNo, "SelectDt", "", "", "", "", "", "", Dtcheck);
                int row = DS.Rows.Count;
                if (row>0)
                {
                    for(int i=0;i<row;i++)
                    {
                        GrdDespatch.Rows.Add();
                        GrdDespatch.Rows[i].Cells["ItemCode"].Value = DS.Rows[i]["ItemCode"].ToString();
                        GrdDespatch.Rows[i].Cells["ItemName"].Value = SW.SWGetTblFld("ItemName", "ViwItemDetails", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells["CustPartNo"].Value = SW.SWGetTblFld("CustomerPartNo", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        GrdDespatch.Rows[i].Cells["Qty"].Value = DS.Rows[i]["POQuantity"].ToString();
                        GrdDespatch.Rows[i].Cells["Uom"].Value = DS.Rows[i]["UOM"].ToString();
                        GrdDespatch.Rows[i].Cells["PurchaseUom"].Value = DS.Rows[i]["PurchaseUom"].ToString();
                        GrdDespatch.Rows[i].Cells["ConvertQty"].Value = DS.Rows[i]["ConversionQty"].ToString();
                        GrdDespatch.Rows[i].Cells["Length"].Value = DS.Rows[i]["ItemLength"].ToString();
                        GrdDespatch.Rows[i].Cells["Width1"].Value = DS.Rows[i]["ItemWidth"].ToString();
                        GrdDespatch.Rows[i].Cells["ThickNess"].Value = DS.Rows[i]["ItemThickness"].ToString();
                        GrdDespatch.Rows[i].Cells["Density"].Value = DS.Rows[i]["Density"].ToString();
                        GrdDespatch.Rows[i].Cells["Weight"].Value = DS.Rows[i]["Weight"].ToString();
                        GrdDespatch.Rows[i].Cells["LayoutNo"].Value = DS.Rows[i]["LayoutNo"].ToString();
                        GrdDespatch.Rows[i].Cells["Rate"].Value = DS.Rows[i]["Rate"].ToString();
                        GrdDespatch.Rows[i].Cells["Remarks"].Value = DS.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void DisplayIssueTable(String LayoutNo, String Type)
        {
            //try
            //{
            //    try
            //    {
            //        DtData1 = BL.SelectSCDc(LayoutNo, Type, "", "", "", "", "", "", Dtcheck);
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        public void DisplayOperationTable(String LayoutNo, String Type)
        {
            //try
            //{
            //    try
            //    {
            //        DtData2 = BL.SelectSCDc(LayoutNo, Type, "", "", "", "", "", "", Dtcheck);
            //    }
            //    catch (Exception ex)
            //    {
            //        MessageBox.Show(ex.Message.ToString());
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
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
       
        private void TxtDesMemoDate_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(LblS2, LblDate, 0);
            //    LblDate.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}            
        }
        
        private void TxtDesMemoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            e.Handled = true;
            //            SW.SWDate(keyascii, TxtDesMemoDate);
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
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void TxtDesMemoDate_Leave(object sender, EventArgs e)
        {
            try
            {
                //LblDate.Visible = false;
                //if (TxtDesMemoDate.Text != "")
                //{
                //    if (TxtDesMemoDate.Text.Length < 10)
                //    {
                //        SW.IsDate(TxtDesMemoDate.Text);
                //        TxtDesMemoDate.Clear();
                //        TxtDesMemoDate.Focus();
                //    }
                //}
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtDesMemoDate.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    MessageBox.Show("DC Date Should be Within the Accounting Year");
                //    TxtDesMemoDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void TxtSCCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                     
                        Callsearch("SubContractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                        FrmV.Show(this);
                     
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtSCCode_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        SW.VisibleF1Hlp(LblS3, LblHelp1, 0);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void TxtSCCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;

                    if ((int)e.KeyCode == keyCode)
                    {
                        
                            Callsearch("SubContractor");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
       
        private void TxtSCCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                     
                        Callsearch("SubContractor");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
       
        private void TxtSCCode_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp1.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void TxtSCName_KeyPress(object sender, KeyPressEventArgs e)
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
        
        private void TxtSchNo_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Sch");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void TxtSchNo_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        SW.VisibleF1Hlp(TxtSchNo, LblHelp1, 0);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void TxtSchNo_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            //    {
            //        int ascii = Convert.ToInt16(e.KeyCode);
            //        if (ascii == 8 || ascii == 46)
            //        {
            //            TxtSchNo.Clear();
            //            TxtSchDate.Clear();
            //            TxtSCPoNo.Clear();
            //            TxtSCPoDate.Clear();
            //            GrdIssue.Rows.Clear();
            //            GrdOperation.Rows.Clear();
            //            GrdDespatch.Rows.Clear();
            //            return;
            //        }
            //        else
            //        {
            //            int keyCode = (int)Keys.F1;
            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("Sch");
            //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //                FrmV.Show(this);
            //            }
            //            else
            //            {
            //                e.SuppressKeyPress = false;
            //                e.Handled = true;
            //            }
            //        }
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void TxtSchNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        int ascii = Convert.ToInt16(e.KeyChar);
            //        if (ascii == 8 || ascii == 46)
            //        {
            //            TxtSchNo.Clear();
            //            TxtSchDate.Clear();
            //            TxtSCPoNo.Clear();
            //            TxtSCPoDate.Clear();
            //            GrdIssue.Rows.Clear();
            //            GrdOperation.Rows.Clear();
            //            GrdDespatch.Rows.Clear();
            //            return;
            //        }
            //        else
            //        {
            //            Callsearch("Sch");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //            FrmV.Show(this);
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
       
        private void TxtSchNo_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp1.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void TxtSchDate_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(TxtSchDate, LblDate, 0);
            //    LblDate.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}            
        }
       
        private void TxtSchDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }
     
        private void TxtSchDate_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblDate.Visible = false;
            //    if (TxtSchDate.Text != "")
            //    {
            //        if (TxtSchDate.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtSchDate.Text);
            //            TxtSchDate.Clear();
            //            TxtSchDate.Focus();
            //        }
            //        else
            //        {
            //            if (SW.EntryDtChkGrt("Schedule Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSchDate.Text), "Despatch Memo Date") == false)
            //            {
            //                TxtSchDate.Text = "";
            //                TxtSchDate.Focus();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void TxtSCPoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                //if (TxtVehicleNo.Text == "")
                //{
                //    if (BtnSubmit.Text == "&Submit")
                //    {
                //        Callsearch("SCPo");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                //        FrmV.Show(this);
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtSCPoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                //if (TxtVehicleNo.Text == "")
                //{
                //    if (BtnSubmit.Text == "&Submit")
                //    {
                //      //  SW.VisibleF1Hlp(LblS5, LblHelp1, 0);
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtSCPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (TxtVehicleNo.Text == "")
            //    {
            //        if ((BtnSubmit.Text == "&Submit") && e.KeyCode != Keys.Escape)
            //        {
            //            int keyCode = (int)Keys.F1;

            //            if ((int)e.KeyCode == keyCode)
            //            {
            //                Callsearch("SCPo");
            //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
            //    else
            //    {
            //        e.SuppressKeyPress = false;
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void TxtSCPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        if (TxtVehicleNo.Text == "")
            //        {
            //            Callsearch("SCPo");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //            FrmV.Show(this);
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
        
        private void TxtSCPoNo_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblHelp1.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void TxtSCPoDate_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    SW.VisibleF1Hlp(LblS6, LblDate, 0);
            //    LblDate.Visible = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}            
        }
        
        private void TxtSCPoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true; 
        }
       
        private void TxtSCPoDate_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblDate.Visible = false;
            //    if (TxtSCPoDate.Text != "")
            //    {
            //        if (TxtSCPoDate.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtSCPoDate.Text);
            //            TxtSCPoDate.Clear();
            //            TxtSCPoDate.Focus();
            //        }
            //        else
            //        {
            //            if (SW.EntryDtChkGrt("SubContractor PO Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSCPoDate.Text), "Despatch Memo Date") == false)
            //            {
            //                TxtSCPoDate.Text = "";
            //                TxtSCPoDate.Focus();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtDesMemoDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        
       
        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtSCPoDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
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
       
        private void GrdDespatch_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 10)
                    {
                            MainVisibleStatus("Disable");
                            //TxtIssJobCardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["JobcardNo"].Value);
                            //TxtIssPartCode.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                            //TxtIssPartName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);
                            //txtDcQty.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Qty"].Value);
                            //GrdIssue.Focus();

                            string ItemType = SW.SWGet_Name("ItemType", "Tbl_JobCard", "JobCardNo", "");

                            //if (DtData1.Rows.Count >= 1)
                            //{
                            //    FillInnerGridIssue(DtData1, "DtData1");
                            //}


                            //if (ChkInnerData(DtData1, "DtData1", TxtIssPartCode.Text, TxtIssJobCardNo.Text) == true)
                            //{
                            //    FillInnerGridIssue(DtData1, "DtData1");
                            //}
                            //if (ChkInnerData(DtData1, "DtData1", "", "") == true)
                            //{
                            //    FillInnerGridIssue(DtData1, "DtData1");
                            //}
                            //else
                            //{

                            //    //if (ItemType == "Material" && CmbDcType.Text=="")
                            //    //{
                            //    //    DataSet DS = new DataSet();
                            //    //    //GrdIssue.Rows.Clear();
                            //    //    //DS = BL.SelectSCDcDS("", "JCItemPending", TxtLocationCode.Text, "", TxtIssJobCardNo.Text, "", "", "", Dtcheck);
                            //    //    //int row = DS.Tables[0].Rows.Count;
                            //    //    //if (row > 0)
                            //    //    //{
                            //    //    //    for (int i = 0; i < row; i++)
                            //    //    //    {
                            //    //    //        GrdIssue.Rows.Add();
                            //    //    //        GrdIssue.Rows[i].Cells[0].Value = "Material";
                            //    //    //        GrdIssue.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                            //    //    //        GrdIssue.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                            //    //    //        GrdIssue.Rows[i].Cells[3].Value = DS.Tables[0].Rows[i]["Norms"].ToString();
                            //    //    //        GrdIssue.Rows[i].Cells[4].Value = "";
                            //    //    //        GrdIssue.Rows[i].Cells[5].Value = DS.Tables[0].Rows[i]["PendingQty"].ToString();
                            //    //    //        GrdIssue.Rows[i].Cells[5].ReadOnly = true;
                            //    //    //        GrdIssue.Rows[i].Cells[6].Value = "0";
                            //    //    //        GrdIssue.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Uom"].ToString();
                            //    //    //    }
                            //    //    //}


                            //    //    //DataTable Dt2 = BL.SelectSCDc(TxtSubConCode.Text, "DCPedningDetails", TxtLocationCode.Text, TxtIssPartCode.Text, TxtIssJobCardNo.Text, "", "", "", Dtcheck);
                            //    //    //if (Dt2.Rows.Count > 0)
                            //    //    //{
                            //    //    //    PopUp PP = new PopUp();
                            //    //    //    PP.Data(Dt2, this, "Subcontractor DC",null);
                            //    //    //    PP.Text = "Previous JobCard Pending Details";
                            //    //    //    PP.ShowDialog();
                            //    //    //}

                            //    //}
                            //}


                            //GrpBoxIss.Left = (this.Width / 2) - (GrpBoxIss.Width / 2);
                            //GrpBoxIss.Top = (this.Height / 3) - (GrpBoxIss.Height / 3);


                            MainVisibleStatus("Disable");
                            //GrpBoxIss.Visible = true;
                            //GrpBoxIss.BringToFront();
                            //GrpBoxOp.Visible = false;
                            LblDelRow.Visible = false;
                        
                         
                    }

                    else if (GrdDespatch.CurrentCell.ColumnIndex == 11)
                    {

                        if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
                            {
                                MainVisibleStatus("Disable");
                                //TxtOpJobCardNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["JobcardNo"].Value);
                                //TxtOpPartNo.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                                //TxtOpPartName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);

                                //GrpBoxOp.Left = (this.Width / 2) - (GrpBoxOp.Width / 2);
                                //GrpBoxOp.Top = (this.Height / 3) - (GrpBoxOp.Height / 3);
                                //if (DtData1.Rows.Count >= 1)
                                //{
                                //    FillInnerGridOp(DtData2, "DtData2");
                                //}
                                MainVisibleStatus("Disable");
                                //GrpBoxOp.Visible = true;
                                //GrpBoxOp.BringToFront();
                            }
                        


                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 9)
                    {
                        //if (Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value) != "")
                        //{
                            GrpBox1.Visible = false;
                            GrpBox2.Visible = false;
                            GrpBox3.Visible = false;
                            GrbShearing.Visible = true;
                            GrpBox1.Visible = false;
                            GrdDespatch.Visible = false;
                            GrpBox3.Visible = false;
                            //GrpBoxIss.Visible = false;
                            //GrpBoxOp.Visible = false;
                            GrbShearing.BringToFront();
                            GrbShearing.Focus();

                            //txtJobCardNo.Text = Convert.ToString(GrdSCGrn.Rows[GrdSCGrn.CurrentRow.Index].Cells[2].Value);
                            TxtShearingItemName.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemName"].Value);
                            TxtShearingItemCode.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["ItemCode"].Value);
                            //TxtLayoutNoMain.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["LayoutNo"].Value);
                            TxtLayOutNo.Text = TxtLayoutNoMain.Text;
                            TxtshearWeight.Text = Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index].Cells["Weight"].Value);
                            txtLength.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["Length"].Value));
                            TxtWidth.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["Width1"].Value));
                            TxtThickness.Text = (Convert.ToString(GrdDespatch.CurrentRow.Cells["ThickNess"].Value));

                            TxtStandard.Text = SW.SWGet_Name("Standard", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                            txtGrade.Text = SW.SWGet_Name("Grade", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text);
                            txtStdname.Text = SW.SWGet_Name("StandardName", "Tbl_StandardMaster", "StandardCode", TxtStandard.Text);
                            txtGradename.Text = SW.SWGet_Name("GradeName", "Tbl_GradeMaster", "GradeCode", txtGrade.Text);
                            //string ProcessType = Convert.ToString(GrdSCGrn.CurrentRow.Cells[0].Value);

                            String RecQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                            //String PndQty = Convert.ToString(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                            double Norms = 0.0000;

                            GrdIssueItem.Rows.Clear();
                            TxtComPonent.Clear();
                            TxtTotalWeightShearing.Text = "0.00000";
                            TxtCutBit.Clear();
                            Txtscrap.Clear();
                            Txtscrapper.Clear();

                            TxtScrapCode.Clear();
                            TxtScrapItemName.Clear();
                            TxtScrapWeight.Clear();
                            TxtDeviation.Clear();
                            InnerDataCheck(DtData6, "DtData6");
                            if (DtData6.Rows.Count >= 1 && Flag == false)
                            {
                                FillInnerGrid5(DtData6, "DtData6");
                                Flag = true;
                                WeightTotal();
                            }
                            InnerDataCheck(DtData5, "DtData1");
                            if (DtData5.Rows.Count >= 1 && Flag == false)
                            {
                                FillInnerGrid5(DtData5, "DtData5");
                                Flag = true;
                                WeightTotal();
                                return;
                            }
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please enter the Layout No",SW.strCompanyName);
                        //    return;
                        //}

                        
                    }
                }


            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdDespatch_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                if (GrdDespatch.CurrentCell.ColumnIndex == 0 )
                {
                    //if (TxtSCPoNo.Text != "")
                    //{
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                        FrmV.Show(this);
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                    //    return;
                    //}
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                {
                    //if (TxtSCPoNo.Text != "")
                    //{
                        Callsearch("Sheet");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                        FrmV.Show(this);
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                    //    return;
                    //}

                }
                      

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdDespatch_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                //{
                //    if (CmbDcType.Text == "With JobCard")
                //    {
                //        LblHelp2.Visible = true;
                //    }
                //}
                //if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                //{
                //    if (CmbDcType.Text == "WithOut JobCard")
                //    {
                //        LblHp1.Visible = true;
                //    }
                //}
                //if (GrdDespatch.CurrentCell.ColumnIndex == 10)
                //{
                //    if (CmbDcType.Text == "WithOut JobCard")
                //    {
                //        LblHp2.Visible = true;
                //    }
                //}
                if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                {
                    //LblHp1.Visible = true;
                }
                if (GrdDespatch.CurrentCell.ColumnIndex == 2 || GrdDespatch.CurrentCell.ColumnIndex == 4 || GrdDespatch.CurrentCell.ColumnIndex == 5)
                {
                  ///  ChkPendingQty();
                }


                if (GrdDespatch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = true;
                if (GrdDespatch.CurrentCell.ColumnIndex ==4)
                {
                    //if (CmbDcType.Text == "Shearing")
                    //{
                    //    if (ShearingStockcheck() == false)
                    //    {
                    //        MessageBox.Show("Stock Qty Mismatched,Please Refresh the process");
                    //        GrdDespatch.CurrentRow.Cells["Qty"].Value = "0.00";
                    //        return;
                    //    }
                    //}
                }
                //if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                //{
                //if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                //{
                    WeightCalNew();
                //}
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void GrdDespatch_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                //if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                //{
                //    if (CmbDcType.Text == "With JobCard")
                //    {
                //        LblHelp2.Visible = false;
                //    }
                //}
                //if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                //{
                //    if (CmbDcType.Text == "Shearing")
                //    {
                //        //if (ShearingStockcheck() == false)
                //        //{
                //        //    MessageBox.Show("Stock Qty Mismatched,Please Refresh the process");
                //        //    GrdDespatch.CurrentRow.Cells["Qty"].Value = "0.00";
                //        //    return;
                //        //}
                //    }
                //}
                //if (GrdDespatch.CurrentCell.ColumnIndex == 2 || GrdDespatch.CurrentCell.ColumnIndex == 4 || GrdDespatch.CurrentCell.ColumnIndex == 5)
                //{
                //   /// ChkPendingQty();
                //}
                //if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                //{
                    //if (GrdDespatch.CurrentCell.ColumnIndex == 4)
                    //{
                        WeightCalNew();
                    //}
                //}

 
                if (GrdDespatch.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }
                else
                {
                    LblDelRow.Visible = false;
                }
                LblInsRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdDespatch_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdDespatch, 0, 13);
                }
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{
                        Callsearch("JobCard");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                        FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                        //    return;
                        //}
                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{
                            Callsearch("Sheet");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                            FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                        //    return;
                        //}
                    }
                    
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }

                if (e.KeyCode == Keys.F2)
                {
                    if (GrdDespatch.RowCount > 1)
                    {
                        if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {

                            String JobCardNo, PartCode, RetItemCode,LayoutNo;
                            JobCardNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value);
                            PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                            RetItemCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                            LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);
                            SW.STRowDeleteNew(GrdDespatch);
                            InnerDataDelF2Outer(DtData1, JobCardNo, PartCode);
                            InnerDataDelF2Outer(DtData2, JobCardNo, PartCode);
                            InnerDataDelF25(DtData5, JobCardNo, RetItemCode, LayoutNo);
                            InnerDataDelF26(DtData6, JobCardNo, RetItemCode, LayoutNo);
                        }
                    }
                }   
            
                else if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdDespatch.Rows.Insert(GrdDespatch.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdDespatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void InnerDataDelF26(DataTable DT1, String JobCardNo, String PartCode, String LayoutNo)
        {
            try
            {
                //String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String VntIssueNo = Convert.ToString(TxtLayoutNoMain.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData6.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData6.Rows[j - 1][1].ToString() == PartCode) && (DtData6.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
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
       
        private void GrdIssue_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdIssue.CurrentCell.ColumnIndex == 1)
            //        {
            //            Callsearch("IssueItem");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //            FrmV.Show(this);
            //         }
                    
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void GrdIssue_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 ||  GrdIssue.CurrentCell.ColumnIndex == 9)
            //    {
            //        GrdIssue.CurrentRow.Cells[6].ReadOnly = false;
            //        ChkStockQty();
            //        CalExpQty();
            //        ChkPendingQty();
            //    }
              
            //    SubTotal();
                 
            //    if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
            //    {
            //        if (GrdIssue.CurrentCell.ColumnIndex == 1)
            //        {
            //            LblInnHelp1.Visible = true;
            //        }
            //    }
            //    if (GrdIssue.RowCount > 1)
            //    {
            //        LblInnRowDel1.Visible = true;
            //    }
            //    else
            //    {
            //        LblInnRowDel1.Visible = false;
            //    }
            //    //if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) == "")
            //    //{
            //    //    if (CmbDcType.Text == "With JobCard")
            //    //    {
            //    //        GrdIssue.CurrentRow.Cells[5].ReadOnly = true;
            //    //        GrdIssue.CurrentRow.Cells[6].ReadOnly = true;
            //    //    }
            //    //}
            //    //else
            //    //{
            //    //    GrdIssue.CurrentRow.Cells[5].ReadOnly = false;
            //    //    GrdIssue.CurrentRow.Cells[6].ReadOnly = false;
            //    //}
            //    if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7)
            //    {
            //        ChkStockQty();
            //        CalExpQty();
            //    }
            //    LblDelRow.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void GrdIssue_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
                

            //     SubTotal();
                
            //    if (GrdIssue.CurrentCell.ColumnIndex == 1)
            //    {
            //        LblInnHelp1.Visible = false;
            //    }
            //    if (GrdIssue.RowCount > 1)
            //    {
            //        LblInnRowDel1.Visible = true;
            //    }
            //    else
            //    {
            //        LblInnRowDel1.Visible = false;
            //    }
            //    if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 || GrdIssue.CurrentCell.ColumnIndex == 9)
            //    {
            //        ChkStockQty();
            //        ChkPendingQty();
            //        CalExpQty();
            //    }
            //    LblDelRow.Visible = false;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void GrdIssue_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdIssue, 1, 13);
            //    }
            //    if (e.KeyCode == Keys.F1)
            //    {
            //        if (Convert.ToString(GrdIssue.CurrentRow.Cells[0].Value) != "")
            //        {

            //            if (GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7 || GrdIssue.CurrentCell.ColumnIndex == 8 ||  GrdIssue.CurrentCell.ColumnIndex == 9)
            //            {
            //                ChkStockQty();
            //                CalExpQty();
            //            }

                     
            //            if (GrdIssue.CurrentCell.ColumnIndex == 1)
            //            {

            //                Callsearch("IssueItem");
            //                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //                FrmV.Show(this);
            //            }
                        

            //        }
            //        else
            //        {
            //            e.SuppressKeyPress = false;
            //        }
            //    }
            //    else if (e.KeyCode == Keys.F2)
            //    {
            //        String JobCardNo, PartCode, IssueCode;
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        PartCode = TxtIssPartCode.Text;
            //        IssueCode = Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value);
            //        SW.STRowDelete(GrdIssue);
            //        InnerDataDelF2(DtData1, JobCardNo, PartCode, IssueCode);
            //    }
            //    SW.SWRowHeaderNo(GrdIssue);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
      
        private void GrdOperation_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{
            //    if (GrdOperation.CurrentCell.ColumnIndex == 0)
            //    {
            //        Callsearch("Operation");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void GrdOperation_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            
        }
        
        private void GrdOperation_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
           
        }
        
        private void GrdOperation_KeyDown(object sender, KeyEventArgs e)
        {
           
        }
       
        private void TxtIssJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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
     
        private void TxtIssPartCode_KeyPress(object sender, KeyPressEventArgs e)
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
        
        private void TxtIssPartName_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtOpJobCardNo_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtOpPartCode_KeyPress(object sender, KeyPressEventArgs e)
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
      
        private void TxtOpPartName_KeyPress(object sender, KeyPressEventArgs e)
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
        
        private void FillInnerGridIssue(DataTable DataTab, String st)
        {
            //try
            //{
            //        String str = null;
            //        str = DataTab.ToString();

            //        if (st == "DtData1")
            //        {
                       
            //            int inti = 0;
            //            int intj = 0;
            //            intj = DataTab.Rows.Count;
            //            int intr = 0;
            //            intr = 0;
            //            GrdIssue.Rows.Clear();
            //            for (inti = 0; inti <= intj - 1; inti++)
            //            {
            //                if ((DtData1.Rows[inti]["LayoutNo"].ToString() == (TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text)) && (DtData1.Rows[inti]["ItemCode"].ToString() == TxtIssPartCode.Text) && (DtData1.Rows[inti]["JobCardNo"].ToString() == TxtIssJobCardNo.Text))
            //                {
            //                    GrdIssue.Rows.Add();
            //                    GrdIssue.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["GroupCode"].ToString();
            //                    GrdIssue.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["IssueItemCode"].ToString();
            //                    GrdIssue.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["IssueItemName"].ToString();
            //                    GrdIssue.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Norms"].ToString();
            //                    GrdIssue.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["IssueType"].ToString();
            //                    GrdIssue.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["JobPndQuantity"].ToString();
            //                    GrdIssue.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["IssueQuantity"].ToString();
            //                    GrdIssue.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Uom"].ToString();
            //                    GrdIssue.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Rate"].ToString();
            //                    GrdIssue.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Amount"].ToString();
            //                    GrdIssue.Rows[intr].Cells[10].Value = DataTab.Rows[inti]["ExpectedQty"].ToString();
            //                    GrdIssue.Rows[intr].Cells[11].Value = DataTab.Rows[inti]["Scrap"].ToString();
            //                    intr += 1;
            //                }
                    
            //            }

            //            if (GrdIssue.Rows.Count==1)
            //            {
            //                GrdIssue.Rows.Add();
            //                GrdIssue.CurrentRow.Cells[1].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
            //                GrdIssue.CurrentRow.Cells[2].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemName"].Value);
            //                GrdIssue.CurrentRow.Cells[7].Value = Convert.ToString(GrdDespatch.CurrentRow.Cells["Uom"].Value);
            //            }

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                //String LayoutNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String LayoutNo = Convert.ToString(TxtLayoutNoMain.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //String JobCardNo = TxtIssJobCardNo.Text;
                        //String PartCode = TxtIssPartCode.Text;

                        if ((DtData1.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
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


        private bool ChkInnerData(DataTable DataTab, String st, string RetCode, string JobCardNo)
        {

            bool ChkInnerData = false;

            if (Convert.ToString(GrdDespatch.CurrentRow.Cells["Uom"].Value) != String.Empty)
            {
                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    //GrdIssue.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;

                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        //if (((DtData1.Rows[inti]["LayoutNo"].ToString() == TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        //{
                        if (((DtData1.Rows[inti]["LayoutNo"].ToString() == TxtLayoutNoMain.Text + "/" + TxtAccYear.Text.Trim()) & (DtData1.Rows[inti]["ItemCode"].ToString() == RetCode) & (DtData1.Rows[inti]["JobCardNo"].ToString() == JobCardNo)))
                        {

                            ChkInnerData = true;
                            intr += 1;
                        }
                    }
                }
            }

            return ChkInnerData;

        }

    


        private void InnerDataDelF2(DataTable DT1, String JobCardNo, String PartCode, String IssueCode)
        {
            try
            {
                //String VntDesMemoNo = Convert.ToString(TxtLocationCode.Text+TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String VntDesMemoNo = Convert.ToString(TxtLayoutNoMain.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][3].ToString() == IssueCode)))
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
      
        private void FillInnerGridOp(DataTable DataTab2, String st)
        {
            //try
            //{
            //    if (Convert.ToString(GrdDespatch.CurrentRow.Cells["JobcardNo"].Value) != String.Empty)
            //    {
            //       String str = null;
            //        str = DataTab2.ToString();
            //        if (st == "DtData2")
            //        {
            //            GrdOperation.Rows.Clear();
            //            int inti = 0;
            //            int intj = 0;
            //            intj = DataTab2.Rows.Count;
            //            int intr = 0;
            //            intr = 0;
            //            for (inti = 0; inti <= intj - 1; inti++)
            //            {
            //                if ((DtData2.Rows[inti]["LayoutNo"].ToString() ==TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData2.Rows[inti]["ItemCode"].ToString() == TxtOpPartNo.Text) && (DtData2.Rows[inti]["JobCardNo"].ToString() == TxtOpJobCardNo.Text))
            //                {
            //                    GrdOperation.Rows.Add();
            //                    GrdOperation.Rows[intr].Cells[0].Value = DataTab2.Rows[inti]["OperationCode"].ToString();
            //                    GrdOperation.Rows[intr].Cells[1].Value = DataTab2.Rows[inti]["OperationName"].ToString();
            //                    GrdOperation.Rows[intr].Cells[2].Value = DataTab2.Rows[inti]["Rate"].ToString();
            //                    intr += 1;
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
        
        private void InnerDataOpDel(DataTable DT2)
        {
            //try
            //{
            //    String LayoutNo = Convert.ToString(TxtLocationCode.Text+TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
            //    int j = 0;
            //    j = DT2.Rows.Count;

            //    if ((j > 0))
            //    {
            //        while ((j > 0))
            //        {
            //            String JobCardNo = TxtOpJobCardNo.Text;
            //            String PartCode = TxtOpPartNo.Text;

            //            if ((DtData2.Rows[j - 1][0].ToString() == LayoutNo & DtData2.Rows[j - 1][1].ToString() == JobCardNo & DtData2.Rows[j - 1][2].ToString() == PartCode))
            //            {
            //                DtData2.Rows.Remove(DtData2.Rows[j - 1]);
            //            }
            //            j -= 1;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }
       
        private void InnerDataOpDelF2(DataTable DT2, String JobCardNo, String PartCode, String OpCode)
        {
            //try
            //{
            //    //String VntDesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
            //    String VntDesMemoNo = Convert.ToString(TxtLayoutNoMain.Text + "/" + TxtAccYear.Text);
            //    int j = 0;
            //    j = DT2.Rows.Count;

            //    if ((j > 0))
            //    {
            //        while ((j > 0))
            //        {
            //            if ((DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][3].ToString() == OpCode)))
            //            {
            //                DtData2.Rows.Remove(DtData2.Rows[j - 1]);
            //            }
            //            j -= 1;
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void ChkStockQty()
        {
            //karthi 21042017
            ////String JobCardNo, MatCode, Type, PartNo,MatName, ReqType = "";
            ////Double IssQty, StkQty, SfItemStk;
            ////StkQty = 0;
            ////IssQty = 0;

            ////DataTable DtItemStock = new DataTable();
            ////DataTable DtOldStock = new DataTable();
            ////string WcCode = "";
            //karthi 21042017


            //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            //{
            //    if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
            //    {
            //        Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        PartNo = TxtIssPartCode.Text;
            //        MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
            //        MatName = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //        ReqType = SW.SWGet_Name("ReqFor", "Tbl_MatReqDt", "JobCardNo", JobCardNo);
            //        if (ReqType == "")
            //        {
            //            if (SW.SWGet_NameTwo("Location", "Tbl_FlowProcessdt", "ItemCode", PartNo.ToString(), "OpNo", "10") != "Inhouse")
            //            {
            //                ReqType = "SUBCONTRACTOR";
            //            }
            //        }
                    
            //        WcCode="";
            //        WcCode=SW.SWGet_NameTwo("WorkCenterCode","Tbl_ItemWorkcenter","ItemCode",MatCode.ToString(),"MainStore","1");
            //        if (WcCode=="")
            //        {
            //            MessageBox.Show("This Item  "+MatCode+"  Workcenter Code Empty",SW.strCompanyName);                 
            //            return;
            //        }
   
            //        if (ReqType == "InHouse")
            //        {
            //            DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo,WcCode.ToString(), "", "", Dtcheck);
            //        }
            //        else if (ReqType.ToUpper() == "SUBCONTRACTOR")
            //        {
            //            DtItemStock = BL.SelectSCDc("", "ItemStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo,WcCode.ToString(), "", "", Dtcheck);
            //        }

            //        else
            //        {
            //            MessageBox.Show("Available Stock Qty in " + MatCode + "  " + MatName + "  is 0", SW.strCompanyName);
            //            GrdIssue.Rows[i].Cells[6].Value = "0.0";

            //        }

            //        if (DtItemStock.Rows.Count > 0)
            //        {
            //            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
            //        }
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            if (IssQty > StkQty)
            //            {
            //                MessageBox.Show("Available Stock Qty in  " + MatCode + "  " + MatName + " is ::" + StkQty, SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";

            //            }
            //        }
            //        else
            //        {
            //            DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck);
            //            if (DtOldStock.Rows.Count > 0)
            //            {
            //                OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
            //            }
            //            if (IssQty > (StkQty + OldQty))
            //            {
            //                MessageBox.Show("Available Stock Qty in  " + MatCode + "  " + MatName + " is ::" + (StkQty + OldQty), SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //            }
            //        }
            //    }
            //    else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Subcontractor Item")
            //    {
            //        StkQty = 0;
            //        IssQty = 0;
            //        SfItemStk = 0;
            //        Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        MatName = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

            //        WcCode="";
            //        WcCode=SW.SWGet_NameTwo("WorkCenterCode","Tbl_FlowProcessDt","RetItemCode",MatCode.ToString(),"","");
            //        if (WcCode=="")
            //        {
            //            MessageBox.Show("This Item  "+MatCode+"  Workcenter Code Empty",SW.strCompanyName);                 
            //            return;
            //        }


            //        DtItemStock = BL.SelectSCDc("Subcontractor Item", "ReworkStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck);
            //        if (DtItemStock.Rows.Count > 0)
            //        {
            //            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
            //        }

            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            if (IssQty > StkQty)
            //            {
            //                MessageBox.Show("Available Stock Qty in  " + MatCode + "  " + MatName + " is ::" + StkQty, SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";

            //            }
            //        }
            //        else
            //        {
            //            DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck);
            //            if (DtOldStock.Rows.Count > 0)
            //            {
            //                OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
            //            }
            //            if (IssQty > (StkQty + OldQty))
            //            {
            //                MessageBox.Show("Available Stock Qty in  " + MatCode + "  " + MatName + " is ::" + (StkQty + OldQty), SW.strCompanyName);
            //                //MessageBox.Show("Available Stock Qty is ::" + (StkQty + OldQty), SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //            }
            //        }
            //    }
            //    else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
            //    {
            //        StkQty = 0;
            //        IssQty = 0;
            //        SfItemStk = 0;
            //        Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        MatName = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

            //        WcCode="";
            //        WcCode=SW.SWGet_NameTwo("WorkCenterCode","Tbl_FlowProcessDt","RetItemCode",MatCode.ToString(),"","");
            //        if (WcCode=="")
            //        {
            //            MessageBox.Show("This Item  "+MatCode+"  Workcenter Code Empty",SW.strCompanyName);                 
            //            return;
            //        }
                     
            //        DtItemStock = BL.SelectSCDc("", "PartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo,WcCode.ToString(), "", "", Dtcheck);
            //        if (DtItemStock.Rows.Count > 0)
            //        {
            //            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
            //        }
            //        SfItemStk = 0;
                 
            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            if (IssQty > (StkQty))
            //            {
            //                MessageBox.Show("Available Stock Qty in  " + MatCode + "  " + MatName + " is ::" + (StkQty + SfItemStk), SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //            }
            //        }
            //        else
            //        {
            //            DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck);
            //            if (DtOldStock.Rows.Count > 0)
            //            {
            //                OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
            //            }
            //            if (IssQty > (StkQty + OldQty))
            //            {
            //                MessageBox.Show("Available Stock Qty in  " + MatCode + "  " + MatName + " is ::" + (StkQty + SfItemStk + OldQty), SW.strCompanyName);
            //                // MessageBox.Show("Available Stock Qty is ::" + (StkQty + SfItemStk + OldQty), SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //            }
            //        }
            //    }
            //}
        }

        private bool ChkStockQtyNew()
        {
            bool chk = true;
            String JobCardNo, MatCode, Type, PartNo,MatName, ReqType = "";
            Double IssQty, StkQty;
            StkQty = 0;
            IssQty = 0;

            DataTable DtItemStock = new DataTable();
            DataTable DtOldStock = new DataTable();

            //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            //{
            //    if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
            //    {
            //        Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        PartNo = TxtIssPartCode.Text;
            //        MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        MatName = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
            //        ReqType = SW.SWGet_Name("ReqFor", "Tbl_MatReqDt", "JobCardNo", JobCardNo);
                    
            //        string WorkCenterCode = SW.SWGet_NameTwo("WorkCenterCode", "Tbl_ItemWorkcenter", "ItemCode", MatCode.ToString(), "MainStore", "1");

            //        if (string.IsNullOrEmpty(ReqType))
            //        {
            //            ReqType = "SubContractor";
            //        }
                    
            //        if (ReqType == "InHouse")
            //        {
            //            DtItemStock = BL.SelectSCDc("", "IssueStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo,WorkCenterCode.ToString(), "", "", Dtcheck);
            //        }
            //        else if (ReqType == "SubContractor")
            //        {
            //            DtItemStock = BL.SelectSCDc("", "ItemStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo,WorkCenterCode.ToString(), "", "", Dtcheck);
            //        }
            //        else
            //        {
            //            MessageBox.Show("Available Stock Qty is 0", SW.strCompanyName);
            //            GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //        }

            //        if (DtItemStock.Rows.Count > 0)
            //        {
            //            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
            //        }
            //        if (IssQty > StkQty)
            //        {
            //            MessageBox.Show("Available Stock Qty in " + MatCode + "  " + MatName + "  is ::" + StkQty, SW.strCompanyName);
            //            chk = false;
            //            return chk;
            //        }
            //    }
            //    else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished" && CmbDcType.Text == "Subcontractor Item")
            //    {
            //        StkQty = 0;
            //        IssQty = 0;
            //       Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        MatName = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);

            //        DtItemStock = BL.SelectSCDc("Subcontractor Item", "ReworkStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo, "", "", "", Dtcheck);
            //        if (DtItemStock.Rows.Count > 0)
            //        {
            //            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
            //        }

            //        if (BtnSubmit.Text == "&Submit")
            //        {
            //            if (IssQty > StkQty)
            //            {
            //                MessageBox.Show("Available Stock Qty " + MatCode + "  " + MatName + "  is ::" + (StkQty), SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //            }
            //        }
            //        else
            //        {
            //            DtOldStock = BL.SelectSCDc(TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "OldQty", TxtLocationCode.Text, Convert.ToString(GrdIssue.Rows[i].Cells[1].Value), JobCardNo, "", "", "", Dtcheck);
            //            if (DtOldStock.Rows.Count > 0)
            //            {
            //                OldQty = Convert.ToDouble(DtOldStock.Rows[0]["OldQty"]);
            //            }
            //            if (IssQty > (StkQty + OldQty))
            //            {
            //                MessageBox.Show("Available Stock Qty  " + MatCode + "  " + MatName + "  is ::" + (StkQty + OldQty), SW.strCompanyName);
            //                GrdIssue.Rows[i].Cells[6].Value = "0.0";
            //            }
            //        }
            //    }
            //    else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
            //    {
            //        StkQty = 0;
            //        IssQty = 0;
            //        Type = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //        JobCardNo = TxtIssJobCardNo.Text;
            //        MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        MatName = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //        IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);


            //        string WorkCenterCode = SW.SWGet_Name("WorkCenterCode", "Tbl_FlowProcessDt", "RetItemCode", MatCode.ToString());
            //        DtItemStock = BL.SelectSCDc("", "PartStock", TxtLocationCode.Text, MatCode.ToString(), JobCardNo,WorkCenterCode, "", "", Dtcheck);
            //        if (DtItemStock.Rows.Count > 0)
            //        {
            //            StkQty = Convert.ToDouble(DtItemStock.Rows[0]["Qty"]);
            //        }
                     
            //        if (IssQty > (StkQty))
            //        {
            //            MessageBox.Show("Available Stock Qty  " + MatCode + "  " + MatName + "  is ::" + (StkQty), SW.strCompanyName);
            //            chk = false;
            //            return chk;
            //        }
            //    }
            //}
            return chk;
        }
        
        private void CalExpQty()
        {
            Double IssQty = 0.0000, Norms = 0.0000,  ExpQty=0.0000,Rate=0;
            //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            //{
            //    IssQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
            //    Norms = Convert.ToDouble(GrdIssue.Rows[i].Cells[3].Value);
            //    Rate = Convert.ToDouble(GrdIssue.Rows[i].Cells[8].Value);

            //    GrdIssue.Rows[i].Cells[9].Value = IssQty * Rate;
            //    String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
            //    String[] sps1;
            //    sps1 = sp1.Split("-".ToCharArray());
            //    GrdIssue.Rows[i].Cells[10].Value = IssQty.ToString();

            //    if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
            //    {
            //        GrdIssue.Rows[i].Cells[10].Value = IssQty.ToString();
            //    }
            //    else if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Material")
            //    {
            //        String MatCode = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //        String GroupCode = SW.SWGet_Name("MainGroup", "ViwItemApprovals", "ItemCode", MatCode);
            //        if (GroupCode == "RM")
            //        {
            //            ExpQty =Math.Round(IssQty / Norms,0);
            //            GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
            //        }
            //        else
            //        {
            //            ExpQty =Math.Round(IssQty / Norms,0);
            //            GrdIssue.Rows[i].Cells[10].Value = ExpQty.ToString();
            //        }
            //    }
            //}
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

        private void TxtSCName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtIssJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtIssPartCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtIssPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOpJobCardNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOpPartCode_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtOpPartName_KeyDown(object sender, KeyEventArgs e)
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

        private void InnerDataDelF2Outer(DataTable DT1, String JobCardNo, String PartCode)
        {
            try
            {
                //String VntDesMemoNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String VntDesMemoNo = Convert.ToString(TxtLayoutNoMain.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;

                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if(DT1==DtData1)
                        {
                            if ((DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData1.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData1.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData1.Rows.Remove(DtData1.Rows[j - 1]);
                            }
                        }
                        else if (DT1 == DtData2)
                        {
                            if ((DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][1].ToString() == JobCardNo)) && (DtData2.Rows[j - 1][0].ToString() == VntDesMemoNo & (DtData2.Rows[j - 1][2].ToString() == PartCode)))
                            {
                                DtData2.Rows.Remove(DtData2.Rows[j - 1]);
                            }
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
      
        private void GrdDespatch_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdDespatch);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssue_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //try
            //{
            //    SW.SWRowHeaderNo(GrdIssue);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdOperation_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            //try
            //{
            //    SW.SWRowHeaderNo(GrdOperation);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtSchDate.Text != "")
                {
                    //if (SW.EntryDtChk("Schedule Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSchDate.Text), "Despatch Date") == false)
                    //{
                    //    TxtSchDate.Text = "";
                    //    TxtSchDate.Focus();
                    //}
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtSCPoDate.Text != "")
            //    {
            //        if (SW.EntryDtChk("SubContractor PO Date", Convert.ToDateTime(TxtDesMemoDate.Text), Convert.ToDateTime(TxtSCPoDate.Text), "Despatch Date") == false)
            //        {
            //            TxtSCPoDate.Text = "";
            //            TxtSCPoDate.Focus();
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void FrmSubDc_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SetFunctionalrights("Production", "Shearing Layout");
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
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                    if (BtnSubmit.Text == "&Update")
                    {
                        //if (SW.ChkReverseData("Despatch Memo No", "Tbl_GateOutwardDt", "TransNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "Type", Scdc, "Gate OutWard") == false)
                        //{
                        //    return;
                        //}
                        //if (SW.ChkReverseData("Despatch Memo No", "Tbl_SCGrnDc", "LayoutNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "", "", "Goods Receipt Note(SubContractor)") == false)
                        //{
                        //    return;
                        //}
                        //if (SW.ChkReverseData("Despatch Memo No", "Tbl_SCGrnHd", "ShearingDCNo", TxtLocationCode.Text + "" + TxtDesMemoNo.Text + "/" + TxtAccYear.Text, "", "", "Goods Receipt Note(SubContractor)") == false)
                        //{
                        //    return;
                        //}
                    }
                }
                ////if (CmbDcType.Text == "General")
                ////{
                //GrdIssueItem.Tag = "SSSSNNNNNS";
                //    GrdDespatch.Tag = "SSSOOSOOOOOOSSNOOOOOOO";
                //    //GrdIssue.Tag = "OSSOOOOOOOOO";
                //    //GrdOperation.Tag = "SSO";
                //}
                //else
                //{
                //   // GrdDespatch.Tag = "OSSOONOSOOOOOOOOOOOOO";
                //    GrdDespatch.Tag = "OSSONSOOOOOOOOOOOOOOOO";
                //    //GrdIssue.Tag = "OOOOOOOOOOOO";
                //    //GrdOperation.Tag = "OOO";
                //}

                
                if (SW.ValidateForm(this))
                {
                    if (GrdDespatch.Rows[0].Cells[1].Value == "" || GrdDespatch.Rows[0].Cells[1].Value == null)
                    {
                        MessageBox.Show("ItemCode should not be empty");
                        return;
                    }
                    if (GrdDespatch.Rows[0].Cells[4].Value == "" || GrdDespatch.Rows[0].Cells[4].Value == null)
                    {
                        MessageBox.Show("Quantity should not be empty");
                        return;
                    }
                    if (GrdIssueItem.Rows[0].Cells[1].Value == "" || GrdIssueItem.Rows[0].Cells[1].Value == null)
                    {
                        MessageBox.Show("Inner ItemCode should not be empty");
                        return;
                    }
                    for (int k1 = 0; k1 < GrdDespatch.Rows.Count - 1; k1++)
                    {
                        string ItemShape = SW.SWGet_Name("ItemShape", "Tbl_Itemhd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[k1].Cells["InnerItemCode"].Value));

                        if (ItemShape == "Solid Round" || ItemShape == "Roll/Coil" || ItemShape == "Profilling Component" || ItemShape == "Hexagonal Bar")
                        {
                            //if (SW.SWGridValidate(GrdIssueItem))
                            //{
                                if (BtnSubmit.Text == "&Submit")
                                {
                                    //if (CmbDcType.Text == "General")
                                    //{
                                    if (ChkStockQtyNew() == false)
                                    {
                                        MessageBox.Show("Stock Qty Mismatched");
                                        return;
                                    }
                                    //}

                                }
                                //if (SW.SWGridValidate(GrdOperation))
                                //{
                                //if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                                //{
                                //    ShearingStockcheck();
                                //    //if (CheckInner() == false)
                                //    //{
                                //    //    return;
                                //    //}

                                //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                //    {
                                //        ChangeRecord(StrAction);
                                //        if (ErrorResult == "No Error")
                                //        {
                                //            StrAction = "Save";
                                //            BtnSubmit.Text = "&Submit";
                                //        }
                                //    }
                                //}
                                //else
                                //{
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    if (ChkInnerStockQty() == false)
                                    {
                                        return;
                                    }
                                    ChangeRecord(StrAction);
                                    if (ErrorResult == "No Error")
                                    {
                                        StrAction = "Save";
                                        BtnSubmit.Text = "&Submit";
                                    }
                                }
                            //}
                            //}

                            //}
                        }
                        else
                        {
                            if (SW.SWGridValidate(GrdDespatch))
                            {
                                if (SW.SWGridValidate(GrdIssueItem))
                                {
                                    if (BtnSubmit.Text == "&Submit")
                                    {
                                        //if (CmbDcType.Text == "General")
                                        //{
                                        if (ChkStockQtyNew() == false)
                                        {
                                            MessageBox.Show("Stock Qty Mismatched");
                                            return;
                                        }
                                        //}

                                    }
                                    //if (SW.SWGridValidate(GrdOperation))
                                    //{
                                    //if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
                                    //{
                                    //    ShearingStockcheck();
                                    //    //if (CheckInner() == false)
                                    //    //{
                                    //    //    return;
                                    //    //}

                                    //    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    //    {
                                    //        ChangeRecord(StrAction);
                                    //        if (ErrorResult == "No Error")
                                    //        {
                                    //            StrAction = "Save";
                                    //            BtnSubmit.Text = "&Submit";
                                    //        }
                                    //    }
                                    //}
                                    //else
                                    //{
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        if (ChkInnerStockQty() == false)
                                        {
                                            return;
                                        }
                                        ChangeRecord(StrAction);
                                        if (ErrorResult == "No Error")
                                        {
                                            StrAction = "Save";
                                            BtnSubmit.Text = "&Submit";
                                        }
                                    }
                                }
                                //}

                                //}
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Production", "Shearing Layout");  
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";                    
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    //DtData5.Clear();
                    //DtData6.Clear();
                    GrdIssueItem.Rows.Clear();
                    //GrdOperation.Rows.Clear();
                    //GrdIssue.Rows.Clear();
                    GrdDespatch.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    TxtAccYear.Clear();
                    //DTP1.Value = DateTime.Now;
                    //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    // FillGrid();
                    //CmbDcType.Enabled = true;
                    //CmbDcType.Text = "General";
                    //CmbLocationType.Text = "Inhouse Location";
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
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
                TxtSDesMemoNo.Clear();
                //TxtSJobCard.Clear();
                //TxtSSCCode.Clear();
                //TxtSSCName.Clear();
                //TxtSLocCode.Clear();
                //TxtSLocName.Clear(); 
                //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                //{
                //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                //}
                FillGrid1();
                TxtSDesMemoNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);               
                MessageBox.Show(ex.Message.ToString());
            }            
        }

        private void TxtSDesMemoNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("ShearingLayout");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(TxtSDesMemoNo,LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ShearingLayout");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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

        private void TxtSDesMemoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            //    {
            //        Callsearch("ShearingLayout");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            //        FrmV.Show(this);
            //    }
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSDesMemoNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdFillGrid.Rows.Clear();
                if (TxtSDesMemoNo.Text != "")
                {
                    DataTable DS = new DataTable();
                    string a = TxtLayoutNoMain.Text + "/" + TxtAccYear.Text;
                    DS = BL.SelectShearingLayout(TxtSDesMemoNo.Text, "FillGrid", TxtAccYear.Text);
                    //DS = BL.SelectSCDcDS(FrmView.listvar, "SelectHD", "", "", "", "", "", "");
                    int row = DS.Rows.Count;
                    if (row > 0)
                    {
                        GrdFillGrid.AutoGenerateColumns = false;
                        GrdFillGrid.DataSource = DS;
                        SW.SWRowHeaderNo(GrdFillGrid);
                        //for (int i = 0; i < row; i++)
                        //{
                        //    GrdFillGrid.Rows.Add();
                        //    GrdFillGrid.Rows[i].Cells[0].Value = DS.Rows[i]["LayoutNo"].ToString();
                        //    GrdFillGrid.Rows[i].Cells[1].Value = DS.Rows[i]["Description"].ToString();
                        //}
                    }
                }
                //FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSDesMemoNo_Leave(object sender, EventArgs e)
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

        private void GrdFillGrid_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
               
                if (Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value) != "" || Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value) != null)
                {

                    if (GrdFillGrid.CurrentCell.ColumnIndex == 2)
                    {
                        SW.SetFunctionalrights("Production", "Shearing Layout");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value);
                        string[] no = sp.Split('/');
                        //TxtDesMemoNo.Text = no[0].Substring(no[0].Length - 8, 8);
                        //TxtDesMemoNo.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value);
                        //TxtAccYear.Text = Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value);
                        ChkRework.Enabled = false;
                        DisplayHeaderTable(sp);
                        DisplayDtTable(sp);
                        //DisplayIssueTable(sp, "SelectIssue");
                        //DisplayOperationTable(sp, "SelectOp");
                        DisplayInnerTable(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value));
                        TbSubDc.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        BtnSubmit.Enabled = true;
                        TbSubDc.Focus();
                    }
                    else if (GrdFillGrid.CurrentCell.ColumnIndex == 3)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Production", "Shearing Layout");
                        //if (MdlAuto.StrDelete == "0")
                        //{
                        //    MessageBox.Show("Delete Not Allowed", SW.strCompanyName);
                        //    return;
                        //}
                        //if (SW.ChkReverseData("Despatch Memo No", "Tbl_GateOutwardDt", "TransNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value), "Type", Scdc, "Gate OutWard"))
                        //{
                        //    if (SW.ChkReverseData("Despatch Memo No", "Tbl_SCGrnDc", "LayoutNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value), "", "", "Goods Receipt Note(SubContractor)"))
                        //    {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    //string LocationCode = SW.SWGet_Name("LocationCode", "Tbl_ScDcHd", "LayoutNo", Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value));
                                    DeleteDtData = BL.SelectShearingLayout(Convert.ToString(GrdFillGrid.CurrentRow.Cells[0].Value), "Delete", TxtAccYear.Text);
                                    //DeleteDtData = BL.SelectSCDc(Convert.ToString(GrdFillGrid.CurrentRow.Cells["LayoutNo"].Value), "Delete", "", "", "", "", "", "", Dtcheck);
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                }
                        //    }
                        //}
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

        private void FrmSubDc_Activated(object sender, EventArgs e)
        {

            //String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            //if (Temp == "")
            //{
            //    MdlAuto.StrUpate = "1";
            //}
            //else
            //{
            //    MdlAuto.StrUpate = "1";
            //}
            //String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsAdmin", "Parent", "Customer Work Order", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            //if (Temp1 == "")
            //{
            //    MdlAuto.StrDelete = "0";
            //}
            //else
            //{
            //    MdlAuto.StrDelete = "1";
            //}

            MdlAuto.StrDelete = "1";
            MdlAuto.StrUpate = "1";

        }

        private void GrdFillGrid_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFillGrid_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdFillGrid);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnOpOk_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    String RetItemCode, RetItemName;
            //    InnerDataOpDel(DtData2);
            //    int count = GrdOperation.RowCount;

            //    for (int i = 0; i < GrdOperation.RowCount - 1; i++)
            //    {
            //        String com = TxtLocationCode.Text+TxtDesMemoNo.Text + "/" + TxtAccYear.Text;
            //        DRow2 = DtData2.NewRow();
            //        DRow2["LayoutNo"] = Convert.ToString(com);
            //        DRow2["JobCardNo"] = TxtOpJobCardNo.Text;
            //        DRow2["ItemCode"] = TxtOpPartNo.Text;
            //        DRow2["OperationCode"] = Convert.ToString(GrdOperation.Rows[i].Cells[0].Value);
            //        DRow2["OperationName"] = Convert.ToString(GrdOperation.Rows[i].Cells[1].Value);
            //        DRow2["Rate"] = Convert.ToString(GrdOperation.Rows[i].Cells[2].Value);
            //        DRow2["SINO"] = Convert.ToInt32(i + 1);
            //        DRow2["RowNo"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
            //        DtData2.Rows.Add(DRow2);
            //        DtAllocate2 = DtData2;
            //    }
            //    MainVisibleStatus("Enable");
            //    GrpBoxOp.Visible = false;

            //    if (ChkRework.Checked == false)
            //    {

            //        if (GrdOperation.RowCount > 1)
            //        {
            //            String sp1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
            //            // String[] sps1;
            //            int RowCount = GrdOperation.RowCount;
            //            RetItemCode = SW.SWGetTblFld("RetItemCode", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
            //            RetItemName = SW.SWGetTblFld("RetItemName", "Tbl_FlowProcessDt", "ItemCode", sp1, "OpCode", Convert.ToString(GrdOperation.Rows[RowCount - 2].Cells[0].Value), "", "");
            //            GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = RetItemCode.ToString();
            //            GrdDespatch.CurrentRow.Cells["RetitemName"].Value = RetItemName.ToString();
            //        }
            //        int j = GrdDespatch.CurrentCell.RowIndex;
            //        GrdDespatch.Rows[j].Cells["RetQty"].Selected = true;
            //        GrdDespatch.CurrentCell = GrdDespatch.Rows[j].Cells["RetQty"];
            //    }
                 
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnOpCancel_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    GrpBoxOp.Visible = false;
            //    GrdDespatch.Visible = true;
            //    MainVisibleStatus("Enable");
            //    GrpBox1.Visible = true;
            //    GrpBox2.Visible = true;
            //    GrpBox3.Visible = true;
            //    DTP1.Visible = true;
               
            //    DTP3.Visible = true;
            //    LblHelp1.Visible = false;
            //    LblHelp2.Visible = false;
            //    LblDate.Visible = false;
            //    GrdOperation.Rows.Clear();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtIssueOk_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    double ExpQty = 0;

            //    ChkStockQty();
            //    CalExpQty();
            //    ChkPendingQty();
            //    Amtwords = 0.00;

            //    if (SW.SWGridValidate(GrdIssue))
            //    {
                  
            //        #region Old code
            //        //Double a = 0.0, VntQty = 0.0;
            //        //int Itemcount = 0;
            //        //VntQty = Convert.ToDouble(txtDcQty.Text);
            //        //Itemcount = SW.ChkRecordsOne("Tbl_BomDt", "ItemCode", TxtIssPartCode.Text);
            //        //if (Itemcount == 1)
            //        //{
            //        //    a = Convert.ToDouble(GrdIssue.Rows[0].Cells[10].Value);
            //        //    if (Convert.ToDouble(VntQty) != a)
            //        //    {
            //        //        MessageBox.Show("Check the Expected Quantity:" + VntQty, SW.strCompanyName);
            //        //        return;
            //        //    }
            //        //}


            //        //for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            //        //{
            //        //    if (Convert.ToString(GrdIssue.Rows[i].Cells[0].Value) == "Semi Finished")
            //        //    {
            //        //        if (Convert.ToDouble(VntQty) != Convert.ToDouble(GrdIssue.Rows[0].Cells[10].Value))
            //        //        {
            //        //            MessageBox.Show("DC Qty and Excepted Qty Mismatched", SW.strCompanyName);
            //        //            return;
            //        //        }
            //        //    }
            //        //}
            //        #endregion

            //        InnerDataDel(DtData1);

            //        int count = GrdIssue.RowCount;
            //        for (int i = 0; i < GrdIssue.RowCount - 1; i++)
            //        {
            //            if (Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value) > 0)
            //            {

            //                String com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;
            //                DRow1 = DtData1.NewRow();
            //                DRow1["LayoutNo"] = Convert.ToString(com);
            //                DRow1["JobCardNo"] = TxtIssJobCardNo.Text;
            //                DRow1["ItemCode"] = TxtIssPartCode.Text;
            //                DRow1["GroupCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[0].Value);
            //                DRow1["IssueItemCode"] = Convert.ToString(GrdIssue.Rows[i].Cells[1].Value);
            //                DRow1["IssueItemName"] = Convert.ToString(GrdIssue.Rows[i].Cells[2].Value);
            //                DRow1["Norms"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[3].Value);
            //                DRow1["IssueType"] = Convert.ToString(GrdIssue.Rows[i].Cells[4].Value);
            //                DRow1["JobPndQuantity"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[5].Value);
            //                DRow1["IssueQuantity"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value);
            //                DRow1["Uom"] = Convert.ToString(GrdIssue.Rows[i].Cells[7].Value);
            //                DRow1["Rate"] = Convert.ToString(GrdIssue.Rows[i].Cells[8].Value);
            //                DRow1["Amount"] = Convert.ToString(GrdIssue.Rows[i].Cells[9].Value);
            //                DRow1["ExpectedQty"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
            //                DRow1["SINo"] = Convert.ToInt32(i + 1);
            //                DRow1["RowNo"] = Convert.ToInt32(GrdDespatch.CurrentCell.RowIndex) + 1;
            //                DRow1["Scrap"] = Convert.ToDouble(GrdIssue.Rows[i].Cells[11].Value);
            //                Amtwords = Amtwords + Convert.ToDouble(GrdIssue.Rows[i].Cells[9].Value);
            //                if (i == 0)
            //                {
            //                    ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
            //                }
            //                else if (ExpQty > Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value))
            //                {
            //                    ExpQty = Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value);
            //                }


            //                if (Convert.ToDouble(GrdIssue.Rows[i].Cells[6].Value) > 0 && Convert.ToDouble(GrdIssue.Rows[i].Cells[10].Value) == 0)
            //                {
            //                    MessageBox.Show("Expteded Qty Misatched", SW.strCompanyName);
            //                    return;
            //                }

            //                DtData1.Rows.Add(DRow1);
            //                DtAllocate1 = DtData1;
            //            }


            //        }
                    
                    

            //        MainVisibleStatus("Enable");
            //        GrpBox1.Visible = true;
            //        GrpBox2.Visible = true;
            //        GrpBox3.Visible = true;
            //        GrpBoxIss.Visible = false;
            //        GrdDespatch.Visible = true;
                 
            //        DTP1.Visible = true;
                   
            //        DTP3.Visible = true;
            //        LblHelp1.Visible = false;
            //        LblHelp2.Visible = false;
            //        LblDate.Visible = false;

            //        //GrdDespatch.CurrentRow.Cells[9].Value = Convert.ToDouble(GrdIssue.CurrentRow.Cells[10].Value);

            //        if (CmbDcType.Text != "General")
            //        {
            //            GrdDespatch.CurrentRow.Cells["RetItemCode"].Value = TxtIssPartCode.Text;
            //            GrdDespatch.CurrentRow.Cells["RetitemName"].Value = TxtIssPartName.Text;
            //        }
            //        GrdDespatch.CurrentRow.Cells["RetQty"].Value = ExpQty.ToString();
            //        GrdDespatch.CurrentRow.Cells["Qty"].Value = ExpQty.ToString();
                    
            //    }
           
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void BtnIssueCancel_Click(object sender, EventArgs e)
        {
            //try
            //{
            //    GrpBoxIss.Visible = false;
            //    GrdDespatch.Visible = true;
            //    MainVisibleStatus("Enable");
            //    GrpBox1.Visible = true;
            //    GrpBox2.Visible = true;
            //    GrpBox3.Visible = true;
            //    DTP1.Visible = true;
               
            //    DTP3.Visible = true;
            //    LblHelp1.Visible = false;
            //    LblHelp2.Visible = false;
            //    LblDate.Visible = false;
            //    GrdIssue.Rows.Clear();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TbSubDc_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbSubDc.SelectedTab.Text == "Edit")
                {
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData5.Rows.Clear();
                    DtData6.Rows.Clear();
                    //GrdOperation.Rows.Clear();
                    //GrdIssue.Rows.Clear();
                    GrdDespatch.Rows.Clear();
                    //GrdFillGrid.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    TxtAccYear.Clear();
                    StrAction = "Save"; 
                    //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    //SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP6);
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    //CmbDcType.Text = "General";
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        DtData2.Rows.Clear();
                        DtData5.Rows.Clear();
                        DtData6.Rows.Clear();
                        //GrdOperation.Rows.Clear();
                        //GrdIssue.Rows.Clear();
                        GrdDespatch.Rows.Clear();
                        SW.SWCntrlsClear(this);
                        TxtAccYear.Clear();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        //SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                        CodeGen();
                        //CmbDcType.Enabled = true;
                        //CmbDcType.Text = "General";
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

        private void TxtIssJobCardNo_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtIssPartCode_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void TxtIssPartName_KeyPress_1(object sender, KeyPressEventArgs e)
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

        private void GrdDespatch_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    if (GrdDespatch.CurrentCell.ColumnIndex == 0)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{
                        //    Callsearch("JobCard");
                        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                        //    FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                        //    return;
                        //}
                    }
                    if (GrdDespatch.CurrentCell.ColumnIndex == 1)
                    {
                        //if (TxtSCPoNo.Text != "")
                        //{
                            Callsearch("Sheet");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                            FrmV.Show(this);
                        //}
                        //else
                        //{
                        //    MessageBox.Show("Please select Purchase Order", SW.strCompanyName);
                        //    return;
                        //}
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

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        LblHp.Visible = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        LblHp.Visible = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
            //try
            //{
            //    CodeGen();
            //    CmbDcType.Focus();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtDesMemoNo_TextChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtSubConCode.Focus();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtSubConCode_TextChanged(object sender, EventArgs e)
        {
            //try
            //{

            //    TxtSCPoNo.Focus();
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void CmbDcType_SelectedIndexChanged(object sender, EventArgs e)
        {
            //GrdDespatch.Rows.Clear();
            //if (CmbDcType.Text == "Shearing")
            //{
            //    TxtSCPoNo.Enabled = false;
            //    GrdDespatch.Columns["JobcardNo"].Visible = false;
            //    GrdDespatch.Columns["Qty"].Visible = true;
            //    GrdDespatch.Columns["PurchaseUom"].Visible = true;
            //    GrdDespatch.Columns["ConvertQty"].Visible = true;
            //    GrdDespatch.Columns["IssueQty"].Visible = false;
            //    GrdDespatch.Columns["Operation"].Visible = false;
            //    GrdDespatch.Columns["RetItemCode"].Visible = false;
            //    GrdDespatch.Columns["RetitemName"].Visible = false;
            //    GrdDespatch.Columns["RetQty"].Visible = false;
            //    GrdDespatch.Columns["Length"].Visible = true;
            //    GrdDespatch.Columns["Width1"].Visible = true;
            //    GrdDespatch.Columns["ThickNess"].Visible = true;
            //    GrdDespatch.Columns["ReqItem"].Visible = true;
            //    GrdDespatch.Columns["LayoutNo"].Visible = true;
            //    GrdDespatch.Columns["Weight"].Visible = true;
            //    GrdDespatch.Columns["Density"].Visible = true;
            //    GrdDespatch.Columns["Rate"].Visible = true;


            //}
            //else if (CmbDcType.Text == "Warehouse")
            //{
            //    TxtSCPoNo.Enabled = true;
            //    GrdDespatch.Columns["JobcardNo"].Visible = false;
            //    GrdDespatch.Columns["Qty"].Visible = true;
            //    GrdDespatch.Columns["PurchaseUom"].Visible = true;
            //    GrdDespatch.Columns["ConvertQty"].Visible = false;
            //    GrdDespatch.Columns["IssueQty"].Visible = false;
            //    GrdDespatch.Columns["Operation"].Visible = false;
            //    GrdDespatch.Columns["RetItemCode"].Visible = false;
            //    GrdDespatch.Columns["RetitemName"].Visible = false;
            //    GrdDespatch.Columns["RetQty"].Visible = false;
            //    GrdDespatch.Columns["Length"].Visible = true;
            //    GrdDespatch.Columns["Width1"].Visible = true;
            //    GrdDespatch.Columns["ThickNess"].Visible = true;
            //    GrdDespatch.Columns["ReqItem"].Visible = false;
            //    GrdDespatch.Columns["LayoutNo"].Visible = false;
            //    GrdDespatch.Columns["Weight"].Visible = true;
            //    GrdDespatch.Columns["Density"].Visible = true;
            //    GrdDespatch.Columns["Rate"].Visible = true;


            //}
            //else
            //{
            //    TxtSCPoNo.Enabled = true;
            //    GrdDespatch.Columns["JobcardNo"].Visible = true;
            //    GrdDespatch.Columns["Qty"].Visible = false;
            //    GrdDespatch.Columns["PurchaseUom"].Visible = false;
            //    GrdDespatch.Columns["ConvertQty"].Visible = false;
            //    GrdDespatch.Columns["IssueQty"].Visible = true;
            //    GrdDespatch.Columns["Operation"].Visible = true;
            //    GrdDespatch.Columns["RetItemCode"].Visible = true;
            //    GrdDespatch.Columns["RetitemName"].Visible = true;
            //    GrdDespatch.Columns["RetQty"].Visible = true;
            //    GrdDespatch.Columns["Length"].Visible = false;
            //    GrdDespatch.Columns["Width1"].Visible = false;
            //    GrdDespatch.Columns["ThickNess"].Visible = false;
            //    GrdDespatch.Columns["ReqItem"].Visible = false;
            //    GrdDespatch.Columns["LayoutNo"].Visible = false;
            //    GrdDespatch.Columns["Weight"].Visible = false;
            //    GrdDespatch.Columns["Density"].Visible = false;
            //    GrdDespatch.Columns["Rate"].Visible = false;
            //}
        }

        private void ChkPendingQty()
        {
            //if (GrdIssue.CurrentCell.ColumnIndex == 5 || GrdIssue.CurrentCell.ColumnIndex == 6 || GrdIssue.CurrentCell.ColumnIndex == 7)
            //{
            //    if (!string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[1].Value)))
            //    {
            //        if (string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[5].Value)))
            //        {
            //            GrdIssue.CurrentRow.Cells[5].Value = 0;
            //        }
            //        if (string.IsNullOrEmpty(Convert.ToString(GrdIssue.CurrentRow.Cells[6].Value)))
            //        {
            //            GrdIssue.CurrentRow.Cells[6].Value = 0;
            //        }
            //        double POQty = Convert.ToDouble(GrdIssue.CurrentRow.Cells[5].Value);
            //        double IssQty = Convert.ToDouble(GrdIssue.CurrentRow.Cells[6].Value);
            //        if (IssQty > (POQty))
            //        {
            //            MessageBox.Show("Available JobCard Pending Qty" + POQty, SW.strCompanyName);
            //            GrdIssue.CurrentRow.Cells[6].Value = "0.0";
            //        }
            //    }
            //}
        }

        private void CmbDcType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
            //try
            //{
            //    SW.VisibleF1Hlp(TxtSLocName, LblHlp, 0);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void TxtSLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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
            //LblHlp.Visible = false;
        }

        private void TxtSLocCode_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtSSCName_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SSCName");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_Enter(object sender, EventArgs e)
        {
            try
            {
                //SW.VisibleF1Hlp(TxtSSCName, LblHelp, 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSSCName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("SSCName");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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

        private void TxtSSCName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SSCName");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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

        private void TxtSSCName_Leave(object sender, EventArgs e)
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

        private void TxtSSCName_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    LblSDate.Visible = false;
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtFrom.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtFrom.Text);
            //            TxtFrom.Clear();
            //            TxtFrom.Focus();
            //        }
            //        else
            //        {
            //            if (TxtTo.Text != "")
            //            {
            //                if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //                {
            //                    TxtFrom.Text = "";
            //                    TxtFrom.Focus();
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            SW.SWDate(keyascii, TxtFrom);
            //            e.Handled = true;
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
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblSDate.Visible = false;
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtFrom.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtFrom.Text);
            //            TxtFrom.Clear();
            //            TxtFrom.Focus();
            //        }
            //        else
            //        {
            //            if (TxtTo.Text != "")
            //            {
            //                if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //                {
            //                    TxtFrom.Text = "";
            //                    TxtFrom.Focus();
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {
            //FillGrid();
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            //try
            //{
            //    LblSDate.Visible = false;
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtFrom.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtFrom.Text);
            //            TxtFrom.Clear();
            //            TxtFrom.Focus();
            //        }
            //        else
            //        {
            //            if (TxtTo.Text != "")
            //            {
            //                if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //                {
            //                    TxtFrom.Text = "";
            //                    TxtFrom.Focus();
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    int keyascii = 0;
            //    keyascii = Convert.ToInt32(e.KeyChar);
            //    if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Tab)
            //    {
            //        if (SW.SWDateChar(keyascii) != 0)
            //        {
            //            SW.SWDate(keyascii, TxtTo);
            //            e.Handled = true;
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
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            //try
            //{
            //    LblSDate.Visible = false;
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtFrom.Text.Length < 10)
            //        {
            //            SW.IsDate(TxtFrom.Text);
            //            TxtFrom.Clear();
            //            TxtFrom.Focus();
            //        }
            //        else
            //        {
            //            if (TxtTo.Text != "")
            //            {
            //                if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //                {
            //                    TxtFrom.Text = "";
            //                    TxtFrom.Focus();
            //                }
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtTo_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void DTP5_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtFrom.Text != "")
            //    {
            //        if (TxtTo.Text != "")
            //        {
            //            if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
            //            {
            //                TxtFrom.Text = "";
            //                TxtFrom.Focus();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            //try
            //{
            //    TxtFrom.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            //try
            //{
            //    if (TxtTo.Text != "")
            //    {
            //        if (TxtFrom.Text != "")
            //        {
            //            if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
            //            {
            //                TxtTo.Text = "";
            //                TxtTo.Focus();
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
        //    try
        //    {
        //        TxtTo.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
        //    }
        //    catch (Exception ex)
        //    {
        //        System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
        //        System.Diagnostics.StackFrame sf = st.GetFrame(0);
        //        BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        }

        private void TxtSJobCard_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("SJobCard");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                FrmV.ShowDialog(this);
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
            //try
            //{
            //    SW.VisibleF1Hlp(TxtSJobCard,LblHlp,0);
            //}
            //catch (Exception ex)
            //{
            //    System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
            //    System.Diagnostics.StackFrame sf = st.GetFrame(0);
            //    MessageBox.Show(ex.Message.ToString());
            //} 
        }

        private void TxtSJobCard_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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

        private void TxtSJobCard_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SJobCard");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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

        private void TxtSJobCard_Leave(object sender, EventArgs e)
        {
           // LblHlp.Visible = true;
        }

        private void TxtSJobCard_TextChanged(object sender, EventArgs e)
        {
            FillGrid();
        }

        private bool ChkInnerStockQty()
        {

            bool ChkInnerStockQty = true;

            DataTable DT = new DataTable();
            DT = BL.SeelctDCInnerStock("InnerChk", Convert.ToString("" + "" + "" + '/' + TxtAccYear.Text),"","", "", DtData1, DtData1);

            int row = DT.Rows.Count;
            if (row > 0)
            {
                if (Convert.ToString(DT.Rows[0]["Result"]) == "OK")
                {
                    ChkInnerStockQty = true;
                }
                else
                {
                    MessageBox.Show("" + Convert.ToString(DT.Rows[0]["Result"]) + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ChkInnerStockQty = false;
                }
            }
            return ChkInnerStockQty;
        }

        private void GrdIssue_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }
        private void ShearingStockcheck()
        {
            DataTable dt = new DataTable();
            DataTable DTMain = new DataTable();
            DataTable DBData = new DataTable();
            DataRow DRow1;
            double Qty = 0.00, MovedQty = 0.00, StkQty = 0.00;
            DTMain.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DTMain.Columns.Add(new DataColumn("PndQty", typeof(double)));
            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {
                DRow1 = DTMain.NewRow();
                DRow1["ItemCode"] = GrdDespatch.Rows[i].Cells["ItemCode"].Value;
                DRow1["PndQty"] = Convert.ToDouble(GrdDespatch.Rows[i].Cells["Qty"].Value);
                DTMain.Rows.Add(DRow1);

            }
            
            for (int i = 0; i < GrdDespatch.RowCount - 1; i++)
            {

                if (DTMain.Rows.Count > 0)
                {
                    DataTable Dt = new DataTable();
                    Dt = BL.SelectSCDc("", "CheckQty", "", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), "", "", "", "", DTMain, DtPOcheck, DtData2);
                    if (Dt.Rows.Count > 0)
                    {
                        StkQty = Convert.ToDouble(Dt.Rows[0]["PndQty"]);
                    }
                }
                else
                {
                    StkQty = 0.00;
                }

                string WorkCenterCode = SW.SWGet_NameTwo("WorkCenterCode", "Tbl_ItemWorkcenter", "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(), "MainStore", "1");
                if (StrAction == "Save")
                {
                    Qty = Convert.ToDouble(SW.SWGet_SumQtyThree("Quantity", "tbl_itemstock", "Locationcode", "", "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(),"WorkCentercode",WorkCenterCode.ToString()));
                    if (StkQty > Qty)
                    {
                        MessageBox.Show(GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString() + " " + "Total Stock is," + Convert.ToDouble(Qty), SW.strCompanyName);
                        GrdDespatch.CurrentRow.Cells["Qty"].Value = 0.00;
                        return;
                    }
                }
                else if (StrAction == "Update")
                {

                    Qty = Convert.ToDouble(SW.SWGet_SumQtyThree("Quantity", "tbl_itemstock", "Locationcode", "", "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString(),"WorkCenterCode",WorkCenterCode.ToString()));
                    MovedQty = Convert.ToDouble(SW.SWGet_SumQtyTwo("POQuantity", "Tbl_SCDcDt", "LayoutNo", ""+ "" + "" + '/' + TxtAccYear.Text, "ItemCode", GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString()));
                    if (StkQty > Qty + MovedQty)
                    {
                        MessageBox.Show(GrdDespatch.Rows[i].Cells["ItemCode"].Value.ToString() + " " + "Total Stock is," + Convert.ToDouble(Qty + MovedQty), SW.strCompanyName);
                        GrdDespatch.CurrentRow.Cells["Qty"].Value = 0.00;
                        return;
                    }
                }
            }
           
        }

        private void GrdDespatch_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {

        }
        private void InnerDataCheck(DataTable DataTab, String st)
        {
            try
            {

                String str = null;
                str = DataTab.ToString();
                if (st == "DtData1")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
                else if (st == "DtData6")
                {
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DataTab.Rows[inti]["ItemCode"].ToString() == TxtShearingItemCode.Text))
                        {
                            Flag = false;
                            return;
                        }
                        else
                        {
                            Flag = true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid5(DataTable DataTab, string st)
        {
            try
            {
                if (GrdDespatch.CurrentRow.Cells["ItemCode"].Value.ToString() != string.Empty)
                {
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtData5")
                    {
                        GrdIssueItem.Rows.Clear();
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            //if ((DtData5.Rows[inti]["LayoutNo"].ToString() == TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)) && (DtData5.Rows[inti]["LayoutNo"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value)))
                            //{
                            if ((DtData5.Rows[inti]["LayoutNo"].ToString() == TxtLayoutNoMain.Text) && (DtData5.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)))
                            {
                                GrdIssueItem.Rows.Add();
                                GrdIssueItem.Rows[intr].Cells["InnerItemCode"].Value = DataTab.Rows[inti]["MaterialCode"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerItemName"].Value = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", DataTab.Rows[inti]["MaterialCode"].ToString());
                                GrdIssueItem.Rows[intr].Cells["InnerUom"].Value = DataTab.Rows[inti]["UOM"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerQty"].Value = DataTab.Rows[inti]["ReqQty"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerLength"].Value = DataTab.Rows[inti]["Length"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerWidth"].Value = DataTab.Rows[inti]["Width"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerThickNess"].Value = DataTab.Rows[inti]["Thickness"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerWeight"].Value = DataTab.Rows[inti]["Weight"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerType"].Value = DataTab.Rows[inti]["StockType"].ToString();
                                GrdIssueItem.Rows[intr].Cells["InnerPo"].Value = DataTab.Rows[inti]["PoNo"].ToString();
                                intr += 1;
                            }
                        }
                        SW.SWRowHeaderNo(GrdIssueItem);
                    }
                    else if (st == "DtData6")
                    {
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if ((DtData6.Rows[inti]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value)) && (DtData6.Rows[inti]["LayoutNo"].ToString() == TxtLayoutNoMain.Text))
                            {
                                TxtScrapCode.Text = DataTab.Rows[inti]["ScrapItemCode"].ToString();
                                TxtScrapItemName.Text = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtScrapCode.Text);
                                TxtScrapWeight.Text = DataTab.Rows[inti]["ScrapWeight"].ToString();
                                TxtDeviation.Text = DataTab.Rows[inti]["Deviation"].ToString();
                                intr += 1;
                            }
                        }
                    }
                    SW.SWRowHeaderNo(GrdIssueItem);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void WeightTotal()
        {
            double Weight = 0.00, Component = 0.00, CutBit = 0.00, Scrap = 0.00, Fg = 0.00;
            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
            {
                Weight += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Component")
                {
                    Component += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Cut Bit")
                {
                    CutBit += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Scrap")
                {
                    Scrap += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }
                else if (Convert.ToString(GrdIssueItem.Rows[i].Cells["InnerType"].Value) == "Finished")
                {
                    Fg += Convert.ToDouble(GrdIssueItem.Rows[i].Cells["InnerWeight"].Value);
                }

            }

            if (TxtScrapWeight.Text == "")
            {
                TxtScrapWeight.Text = "0.00000";
            }
            if (TxtDeviation.Text == "")
            {
                TxtDeviation.Text = "0.00000";
            }

            if (TxtshearWeight.Text == "")
            {
                TxtshearWeight.Text = "0.00000";
            }

            TxtTotalWeightShearing.Text = Convert.ToDouble(Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text)).ToString("0.00000");
            TxtBalance.Text = Convert.ToDouble(Convert.ToDouble(TxtshearWeight.Text) - (Weight + Convert.ToDouble(TxtScrapWeight.Text) + Convert.ToDouble(TxtDeviation.Text))).ToString("0.00000");
            TxtComPonent.Text = Component.ToString();
            TxtCutBit.Text = CutBit.ToString();
            txtfgWeight.Text = Fg.ToString();
            Txtscrap.Text = Convert.ToDouble(Scrap + Convert.ToDouble(TxtScrapWeight.Text)).ToString();
            Scrap = Convert.ToDouble(Txtscrap.Text);
            if (Scrap > 0)
            {
                Txtscrapper.Text = Math.Round((Scrap / (Component + Fg + CutBit)) * 100, 2).ToString();
            }
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }
        private void WeightCal()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerType"].Value) == "Finished")
            {  
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {
                    string Item = GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString();
                    string MainItem = SW.SWGet_Name("Itemcode", "tbl_Flowprocessdt", "RetItemCode", Item);
                    DataSet Dtitem = new DataSet();
                    DataTable Dt = new DataTable();
                    Dtitem = BL.SelectSCDcDS("", "GetBomItem", "", MainItem, "", "", "", "", Dt);
                    if (Dtitem.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Dtitem.Tables[0].Rows.Count; i++)
                        {
                            string BlankItem = Dtitem.Tables[0].Rows[i]["MaterialCode"].ToString();
                            Double Weit = Convert.ToDouble(Dtitem.Tables[0].Rows[i]["WeightQty"]);
                            weight = weight + Weit;
                        }
                    }
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;



                }
               
            }
            else
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {

                    weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString()));
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;

                }
                else
                {
                    Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text));

                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;

                    SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerLength"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value), out Area);
                    // Area = (Density * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value)) / 1000000;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area * IssQty;
                }
            }


            WeightTotal();
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }

        private void WeightCal1()
        {
            double weight = 0.00, IssQty = 0.00, Area = 0.00, Density = 0.00;

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerType"].Value) == "Finished")
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {
                    string Item = GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString();
                    string MainItem = SW.SWGet_Name("Itemcode", "tbl_Flowprocessdt", "RetItemCode", Item);
                    DataSet Dtitem = new DataSet();
                    DataTable Dt = new DataTable();
                    Dtitem = BL.SelectSCDcDS("", "GetBomItem", "", MainItem, "", "", "", "", Dt);
                    if (Dtitem.Tables[0].Rows.Count > 0)
                    {
                        for (int i = 0; i < Dtitem.Tables[0].Rows.Count; i++)
                        {
                            string BlankItem = Dtitem.Tables[0].Rows[i]["MaterialCode"].ToString();
                            Double Weit = Convert.ToDouble(Dtitem.Tables[0].Rows[i]["WeightQty"]);
                            weight = weight + Weit;
                        }
                    }
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;



                }

            }
            else
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value) != "")
                {

                    weight = Convert.ToDouble(SW.SWGet_Name("WeightQty", "Tbl_ItemHd", "ItemCode", GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value.ToString()));
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;
                    Area = weight * IssQty;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area;

                }
                else
                {
                    Density = Convert.ToDouble(SW.SWGet_Name("Density", "Tbl_ItemHd", "ItemCode", TxtShearingItemCode.Text));

                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value) == "")
                    {
                        GrdIssueItem.CurrentRow.Cells["InnerQty"].Value = "0.00";
                    }
                    IssQty = Convert.ToDouble(GrdIssueItem.CurrentRow.Cells["InnerQty"].Value);
                    //Area = ((Length * Width * Thickness * Density)/1000000) * IssQty;

                    SW.MaterialWeightCalculation(Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerItemCode"].Value), Convert.ToDouble(Density), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerLength"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerWidth"].Value), Convert.ToString(GrdIssueItem.CurrentRow.Cells["InnerThickNess"].Value), out Area);
                    // Area = (Density * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[4].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[5].Value) * Convert.ToDouble(GrdIssueItem.CurrentRow.Cells[6].Value)) / 1000000;
                    GrdIssueItem.CurrentRow.Cells["InnerWeight"].Value = Area * IssQty;
                }
            }


            WeightTotal();
            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
            {
                TxtTotalWeightShearing.BackColor = Color.Red;
            }
            else
            {
                TxtTotalWeightShearing.BackColor = Color.Green;
            }
        }

        private void GrdIssueItem_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode;
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {

                keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                        {
                            if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                            {
                                Callsearch("InnerItem");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                                FrmV.ShowDialog(this);
                               
                            }
                            else
                            {
                                Callsearch("InnerItemFG");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                                FrmV.ShowDialog(this);
                              
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                            return;
                        }
                    }
                    
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 9)
            {
                 keyCode = (int)Keys.F1;
                 if ((int)e.KeyCode == keyCode)
                 {
                     if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                     {
                         if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() == "Component")
                         {
                             Callsearch("InnerPo");
                             SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                             FrmV.ShowDialog(this);
                         }
                     }
                 }
                 else
                 {
                     e.SuppressKeyPress = false;
                     e.Handled = true;
                 }
            }

            keyCode = (int)Keys.F2;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

                SW.SWGridLastColRowGen(GrdIssueItem, 0, 13);
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (GrdIssueItem.Rows.Count > 0)
                {
                    String JobCardNo, PartCode, LayoutNo;
                    PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                    LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                    SW.STRowDelete(GrdIssueItem);
                    InnerDataDelF25(DtData1, "", PartCode, LayoutNo);
                }
            }
            SW.SWRowHeaderNo(GrdIssueItem);
        }

        private void GrdIssueItem_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                        {
                            if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                            {
                                Callsearch("InnerItem");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                            else
                            {
                                Callsearch("InnerItemFG");
                                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                                FrmV.ShowDialog(this);
                                e.Handled = true;
                            }
                        }
                        else
                        {
                            MessageBox.Show("Please select the Type", SW.strCompanyName);
                            return;
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }

                }
                e.Handled = true;
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 9)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() == "Component")
                        {
                            Callsearch("InnerPo");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                e.Handled = true;
            }
        }

        private void GrdIssueItem_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdIssueItem.CurrentCell.ColumnIndex == 1)
            {
                if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "")
                    {
                        if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() != "Finished")
                        {
                            Callsearch("InnerItem");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                            FrmV.ShowDialog(this);
                            
                        }
                        else
                        {
                            Callsearch("InnerItemFG");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                            FrmV.ShowDialog(this);
                            
                        }

                    }
                    else
                    {
                        MessageBox.Show("Please select the Type", SW.strCompanyName);
                        return;
                    }
                }
                else
                {
                    MessageBox.Show("Please select the Type", SW.strCompanyName);
                    return;
                }
            }
            if (GrdIssueItem.CurrentCell.ColumnIndex == 9)
            {
                if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value != null)
                {
                    if (GrdIssueItem.CurrentRow.Cells["InnerType"].Value.ToString() == "Component")
                    {
                        Callsearch("InnerPo");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                        FrmV.ShowDialog(this);
                    }
                }
            }

        }

        private void GrdIssueItem_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //if (GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7)
            //{
            //    WeightCal();
            //}
            //WeightTotal();
            if (GrdIssueItem.CurrentCell.ColumnIndex == 4 || GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7)
            {
                WeightCal1();
            }
            else if (GrdIssueItem.CurrentCell.ColumnIndex == 8)
            {
                WeightTotal();
            }
            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != null)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Component")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                }
            }
        }
        private void InnerDataDelF25(DataTable DT1, String JobCardNo, String PartCode, string LayoutNo)
        {
            try
            {
                //String VntIssueNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String VntIssueNo = Convert.ToString(TxtLayoutNoMain.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtData5.Rows[j - 1][0].ToString() == VntIssueNo) && (DtData5.Rows[j - 1][1].ToString() == PartCode) && (DtData5.Rows[j - 1]["LayoutNo"].ToString() == LayoutNo))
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

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                for (int k1 = 0; k1 < GrdIssueItem.Rows.Count - 1; k1++)
                {
                    string ItemShape = SW.SWGet_Name("ItemShape", "Tbl_Itemhd", "ItemCode", Convert.ToString(GrdIssueItem.Rows[k1].Cells["InnerItemCode"].Value));

                    if (ItemShape == "Solid Round" || ItemShape == "Roll/Coil" || ItemShape == "Profilling Component" || ItemShape == "Hexagonal Bar")
                    {
                        string standard = "";
                        string grade = "";
                        double length = 0.00;
                        double width = 0.00;
                        double thickness = 0.00;

                        for (int k = 0; k < GrdIssueItem.Rows.Count - 1; k++)
                        {
                            if (Convert.ToString(GrdIssueItem.Rows[k].Cells["InnerType"].Value) == "Component")
                            {
                                //if (Convert.ToString(GrdIssueItem.Rows[k].Cells["InnerPO"].Value) == "")
                                //{
                                //    MessageBox.Show("Po No Should not Empty : RoWNo :" + (k + 1) + "");
                                //    return;
                                //}
                            }
                        }
                        WeightTotal();
                        //if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                        //{
                        //    MessageBox.Show("Weight Mismatched", SW.strCompanyName);
                        //}
                        if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                        {
                            MessageBox.Show("Input Weight and Output Weight Mismatched", SW.strCompanyName);
                            return;
                        }
                        InnerDataDel5(DtData5);
                        InnerDataDel6(DtData6);
                        //string com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;
                        string com = TxtLayoutNoMain.Text + "/" + TxtAccYear.Text;
                        for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                        {
                            DRow5 = DtData5.NewRow();
                            DRow5["LayoutNo"] = TxtLayoutNoMain.Text;
                            DRow5["ItemCode"] = GrdDespatch.CurrentRow.Cells["ItemCode"].Value;
                            //DRow5["LayoutNo"] = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value;
                            // DRow5["ReceivedQty"] = GrdDespatch.CurrentRow.Cells["Qty"].Value;
                            DRow5["MaterialCode"] = GrdIssueItem.Rows[i].Cells["InnerItemCode"].Value;
                            DRow5["MaterialName"] = GrdIssueItem.Rows[i].Cells["InnerItemName"].Value;
                            DRow5["UOM"] = GrdIssueItem.Rows[i].Cells["InnerUom"].Value;
                            DRow5["ReqQty"] = GrdIssueItem.Rows[i].Cells["InnerQty"].Value;
                            DRow5["Length"] = GrdIssueItem.Rows[i].Cells["InnerLength"].Value;
                            DRow5["Width"] = GrdIssueItem.Rows[i].Cells["InnerWidth"].Value;
                            DRow5["Thickness"] = GrdIssueItem.Rows[i].Cells["InnerThickNess"].Value;
                            DRow5["Weight"] = GrdIssueItem.Rows[i].Cells["InnerWeight"].Value;
                            DRow5["StockType"] = GrdIssueItem.Rows[i].Cells["InnerType"].Value;
                            DRow5["PoNo"] = GrdIssueItem.Rows[i].Cells["InnerPo"].Value;
                            DRow5["RowNo"] = Convert.ToInt16(GrdDespatch.CurrentRow.Index + 1);
                            DRow5["SLNO"] = Convert.ToInt32(i) + 1;
                            DtData5.Rows.Add(DRow5);
                            DtAllocate5 = DtData5;
                        }

                        if (TxtScrapCode.Text != "")
                        {
                            DRow6 = DtData6.NewRow();
                            DRow6["LayoutNo"] = TxtLayoutNoMain.Text;
                            DRow6["ItemCode"] = GrdDespatch.CurrentRow.Cells["ItemCode"].Value;
                            //DRow6["LayoutNo"] = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value;
                            DRow6["ScrapItemCode"] = TxtScrapCode.Text;
                            DRow6["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00000" : TxtScrapWeight.Text;
                            DRow6["Deviation"] = TxtDeviation.Text == "" ? "0.00000" : TxtDeviation.Text;
                            DRow6["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                            DRow6["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                            DRow6["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                            DRow6["TotalWeight"] = TxtTotalWeightShearing.Text == "" ? "0.00000" : TxtTotalWeightShearing.Text;
                            DRow6["PType"] = "SC DC";
                            DtData6.Rows.Add(DRow6);
                            DtAllocate6 = DtData6;
                        }

                        MainVisibleStatus("Enable");

                        GrbShearing.Visible = false;
                        GrpBox1.Visible = true;
                        GrdDespatch.Visible = true;
                        GrpBox3.Visible = true;
                        //GrpBoxIss.Visible = false;
                        //GrpBoxOp.Visible = false;
                        GrpBox1.Visible = true;
                        GrpBox2.Visible = true;
                        GrpBox3.Visible = true;
                        // GrbShearing.SendToBack();
                        // GrbShearing.Focus();

                        standard = TxtStandard.Text;
                        grade = txtGrade.Text;

                        for (int j = 0; j < GrdIssueItem.Rows.Count - 1; j++)
                        {
                            if (Convert.ToString(GrdIssueItem.Rows[j].Cells[0].Value) == "Cut Bit" && Convert.ToString(GrdIssueItem.Rows[j].Cells[1].Value) == "")
                            {
                                length += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[5].Value);
                                width += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[6].Value);
                                thickness += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[7].Value);


                                DataTable DTFillnew = new DataTable();
                                DTFillnew = BL.ShearingLayout(standard, grade, Convert.ToString(thickness), 0, Convert.ToString(length), Convert.ToString(width), "FillGridItem", new DataTable(), new DataTable(), new DataTable(),"");

                                if (DTFillnew.Rows.Count > 0)
                                {
                                    MessageBox.Show("This Entry in row '" + j + "' already exists in Item Master with ItemCode :'" + DTFillnew.Rows[0]["Itemcode"].ToString() + "'");
                                    GrbShearing.Visible = true;
                                    GrpBox1.Visible = false;
                                    GrdDespatch.Visible = false;
                                    GrpBox3.Visible = false;
                                    //GrpBoxIss.Visible = false;
                                    //GrpBoxOp.Visible = false;
                                    GrpBox1.Visible = false;
                                    GrpBox2.Visible = false;
                                    GrpBox3.Visible = false;
                                }
                                else
                                {
                                    GrbShearing.Visible = false;
                                    GrpBox1.Visible = true;
                                    GrdDespatch.Visible = true;
                                    GrpBox3.Visible = true;
                                    //GrpBoxIss.Visible = false;
                                    //GrpBoxOp.Visible = false;
                                    GrpBox1.Visible = true;
                                    GrpBox2.Visible = true;
                                    GrpBox3.Visible = true;
                                }
                            }
                        }
                    }
                    else
                    {
                        if (SW.SWGridValidate(GrdIssueItem))
                        {
                            string standard = "";
                            string grade = "";
                            double length = 0.00;
                            double width = 0.00;
                            double thickness = 0.00;

                            for (int k = 0; k < GrdIssueItem.Rows.Count - 1; k++)
                            {
                                if (Convert.ToString(GrdIssueItem.Rows[k].Cells["InnerType"].Value) == "Component")
                                {
                                    //if (Convert.ToString(GrdIssueItem.Rows[k].Cells["InnerPO"].Value) == "")
                                    //{
                                    //    MessageBox.Show("Po No Should not Empty : RoWNo :" + (k + 1) + "");
                                    //    return;
                                    //}
                                }
                            }
                            WeightTotal();
                            //if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                            //{
                            //    MessageBox.Show("Weight Mismatched", SW.strCompanyName);
                            //}
                            if (Convert.ToDouble(TxtshearWeight.Text) != Convert.ToDouble(TxtTotalWeightShearing.Text))
                            {
                                MessageBox.Show("Input Weight and Output Weight Mismatched", SW.strCompanyName);
                                return;
                            }
                            InnerDataDel5(DtData5);
                            InnerDataDel6(DtData6);
                            //string com = TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text;
                            string com = TxtLayoutNoMain.Text + "/" + TxtAccYear.Text;
                            for (int i = 0; i < GrdIssueItem.Rows.Count - 1; i++)
                            {
                                DRow5 = DtData5.NewRow();
                                DRow5["LayoutNo"] = TxtLayoutNoMain.Text;
                                DRow5["ItemCode"] = GrdDespatch.CurrentRow.Cells["ItemCode"].Value;
                                //DRow5["LayoutNo"] = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value;
                                // DRow5["ReceivedQty"] = GrdDespatch.CurrentRow.Cells["Qty"].Value;
                                DRow5["MaterialCode"] = GrdIssueItem.Rows[i].Cells["InnerItemCode"].Value;
                                DRow5["MaterialName"] = GrdIssueItem.Rows[i].Cells["InnerItemName"].Value;
                                DRow5["UOM"] = GrdIssueItem.Rows[i].Cells["InnerUom"].Value;
                                DRow5["ReqQty"] = GrdIssueItem.Rows[i].Cells["InnerQty"].Value;
                                DRow5["Length"] = GrdIssueItem.Rows[i].Cells["InnerLength"].Value;
                                DRow5["Width"] = GrdIssueItem.Rows[i].Cells["InnerWidth"].Value;
                                DRow5["Thickness"] = GrdIssueItem.Rows[i].Cells["InnerThickNess"].Value;
                                DRow5["Weight"] = GrdIssueItem.Rows[i].Cells["InnerWeight"].Value;
                                DRow5["StockType"] = GrdIssueItem.Rows[i].Cells["InnerType"].Value;
                                DRow5["PoNo"] = GrdIssueItem.Rows[i].Cells["InnerPo"].Value;
                                DRow5["RowNo"] = Convert.ToInt16(GrdDespatch.CurrentRow.Index + 1);
                                DRow5["SLNO"] = Convert.ToInt32(i) + 1;
                                DtData5.Rows.Add(DRow5);
                                DtAllocate5 = DtData5;
                            }

                            if (TxtScrapCode.Text != "")
                            {
                                DRow6 = DtData6.NewRow();
                                DRow6["LayoutNo"] = TxtLayoutNoMain.Text;
                                DRow6["ItemCode"] = GrdDespatch.CurrentRow.Cells["ItemCode"].Value;
                                //DRow6["LayoutNo"] = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value;
                                DRow6["ScrapItemCode"] = TxtScrapCode.Text;
                                DRow6["ScrapWeight"] = TxtScrapWeight.Text == "" ? "0.00000" : TxtScrapWeight.Text;
                                DRow6["Deviation"] = TxtDeviation.Text == "" ? "0.00000" : TxtDeviation.Text;
                                DRow6["ComponentWeight"] = TxtComPonent.Text == "" ? "0.00" : TxtComPonent.Text;
                                DRow6["CutBitWeight"] = TxtCutBit.Text == "" ? "0.00" : TxtCutBit.Text;
                                DRow6["ScrapPer"] = Txtscrapper.Text == "" ? "0.00" : Txtscrapper.Text;
                                DRow6["TotalWeight"] = TxtTotalWeightShearing.Text == "" ? "0.00000" : TxtTotalWeightShearing.Text;
                                DRow6["PType"] = "SC DC";
                                DtData6.Rows.Add(DRow6);
                                DtAllocate6 = DtData6;
                            }

                            MainVisibleStatus("Enable");

                            GrbShearing.Visible = false;
                            GrpBox1.Visible = true;
                            GrdDespatch.Visible = true;
                            GrpBox3.Visible = true;
                            //GrpBoxIss.Visible = false;
                            //GrpBoxOp.Visible = false;
                            GrpBox1.Visible = true;
                            GrpBox2.Visible = true;
                            GrpBox3.Visible = true;
                            // GrbShearing.SendToBack();
                            // GrbShearing.Focus();

                            standard = TxtStandard.Text;
                            grade = txtGrade.Text;

                            for (int j = 0; j < GrdIssueItem.Rows.Count - 1; j++)
                            {
                                if (Convert.ToString(GrdIssueItem.Rows[j].Cells[0].Value) == "Cut Bit" && Convert.ToString(GrdIssueItem.Rows[j].Cells[1].Value) == "")
                                {
                                    length += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[5].Value);
                                    width += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[6].Value);
                                    thickness += Convert.ToDouble(GrdIssueItem.Rows[j].Cells[7].Value);


                                    DataTable DTFillnew = new DataTable();
                                    DTFillnew = BL.ShearingLayout(standard, grade, Convert.ToString(thickness), 0, Convert.ToString(length), Convert.ToString(width), "FillGridItem", new DataTable(), new DataTable(), new DataTable(),"");

                                    if (DTFillnew.Rows.Count > 0)
                                    {
                                        MessageBox.Show("This Entry in row '" + j + "' already exists in Item Master with ItemCode :'" + DTFillnew.Rows[0]["Itemcode"].ToString() + "'");
                                        GrbShearing.Visible = true;
                                        GrpBox1.Visible = false;
                                        GrdDespatch.Visible = false;
                                        GrpBox3.Visible = false;
                                        //GrpBoxIss.Visible = false;
                                        //GrpBoxOp.Visible = false;
                                        GrpBox1.Visible = false;
                                        GrpBox2.Visible = false;
                                        GrpBox3.Visible = false;
                                    }
                                    else
                                    {
                                        GrbShearing.Visible = false;
                                        GrpBox1.Visible = true;
                                        GrdDespatch.Visible = true;
                                        GrpBox3.Visible = true;
                                        //GrpBoxIss.Visible = false;
                                        //GrpBoxOp.Visible = false;
                                        GrpBox1.Visible = true;
                                        GrpBox2.Visible = true;
                                        GrpBox3.Visible = true;
                                    }
                                }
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
        private void InnerDataDel5(DataTable DT1)
        {
            try
            {
                //String LayoutNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String LayoutNo = Convert.ToString(TxtLayoutNoMain.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                       // String LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                        if ((DtData5.Rows[j - 1][0].ToString() == LayoutNo) && DtData5.Rows[j - 1][1].ToString() == PartCode)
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

        private void InnerDataDel6(DataTable DT1)
        {
            try
            {
                //String LayoutNo = Convert.ToString(TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text);
                String LayoutNo = Convert.ToString(TxtLayoutNoMain.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        String PartCode = Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value);
                       // String LayoutNo = Convert.ToString(GrdDespatch.CurrentRow.Cells["LayoutNo"].Value);

                        if ((DtData6.Rows[j - 1][0].ToString() == LayoutNo) && DtData6.Rows[j - 1][1].ToString() == PartCode)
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

        private void BtnShearingCancel_Click(object sender, EventArgs e)
        {
            MainVisibleStatus("Enable");
           
            GrbShearing.Visible = false;
            GrpBox1.Visible = true;
            GrdDespatch.Visible = true;
            GrpBox3.Visible = true;
            //GrpBoxIss.Visible = false;
            //GrpBoxOp.Visible = false;
            GrpBox1.Visible = true;
            GrpBox2.Visible = true;
            GrpBox3.Visible = true;
            GrbShearing.SendToBack();

        }

        private void TxtScrapCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ScrapCode");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
            FrmV.Show(this);
        }

        private void TxtScrapCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Escape)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ScrapCode");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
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

        private void TxtScrapCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("ScrapCode");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ShearingLayout");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtScrapWeight_KeyPress(object sender, KeyPressEventArgs e)
        {

            //if (TxtScrapCode.Text != "")
            //{
            //    SW.FlexAllowNumeric(TxtScrapWeight, e);
            //}
            //else
            //{
            //    e.Handled = true;
            //}
        }

        private void TxtScrapWeight_Validated(object sender, EventArgs e)
        {
            //if (TxtScrapWeight.Text == "" || TxtScrapWeight.Text == "." || TxtScrapWeight.Text == "0.00000")
            //{
            //    TxtScrapWeight.Text = "0.00000";
            //}
            //Txtscrap.Text = TxtScrapWeight.Text;
            //WeightTotal();
            decimal scrapWeight;

            // Empty or invalid format
            if (!decimal.TryParse(TxtScrapWeight.Text, out scrapWeight))
            {
                TxtScrapWeight.Text = "0.00000";
            }
            // Negative value check
            else if (scrapWeight < 0)
            {
                MessageBox.Show("Scrap weight should not be negative", "Validation");
                TxtScrapWeight.Text = "0.00000";
                TxtScrapWeight.Focus();
                return;
            }

            // Format to 5 decimal places
            TxtScrapWeight.Text = scrapWeight.ToString("0.00000");

            // Copy value
            Txtscrap.Text = TxtScrapWeight.Text;

            // Recalculate total
            WeightTotal();
        }

        private void TxtDeviation_Validated(object sender, EventArgs e)
        {
            if (TxtDeviation.Text == "" || TxtDeviation.Text == "." || TxtDeviation.Text == "0.00000")
            {
                TxtDeviation.Text = "0.00000";
            }
            WeightTotal();
        }

        private void TxtDeviation_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(TxtDeviation, e);
        }
        private void WeightCalNew()
        {
            double Length = 0.00, Width = 0.00, Thickness = 0.00, Density = 0.00, Qty = 0.00, Weight = 0.00;
            

            if (Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value) != "")
            {
                Qty = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Qty"].Value);
                Length = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Length"].Value);
                Width = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Width1"].Value);
                Thickness = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["ThickNess"].Value);
                Density = Convert.ToDouble(GrdDespatch.CurrentRow.Cells["Density"].Value);
                String S = Convert.ToString(GrdDespatch.CurrentRow.Cells["Uom"].Value);
                String S1 = Convert.ToString(GrdDespatch.CurrentRow.Cells["PurchaseUom"].Value);
                if (S == "KGS" && S1 == "KGS")
                {
                    GrdDespatch.CurrentRow.Cells["Weight"].Value = Qty;
                }
                else
                {
                    SW.MaterialWeightCalculation(Convert.ToString(GrdDespatch.CurrentRow.Cells["ItemCode"].Value), Convert.ToDouble(Density), Convert.ToString(Length), Convert.ToString(Width), Convert.ToString(Thickness), out Weight);
                    //  Weight = ((Length * Width * Thickness * Density) / 1000000) * Qty;
                    GrdDespatch.CurrentRow.Cells["Weight"].Value = Weight * Qty;
                }
            }
        }

        private void GrdDespatch_CellEndEdit(object sender, DataGridViewCellEventArgs e)
        {
            //if (CmbDcType.Text == "Shearing" || CmbDcType.Text == "Warehouse")
            //{
            //    if (GrdDespatch.CurrentCell.ColumnIndex == 4)
            //    {
            //        ShearingStockcheck();
            //    }
            //    if (GrdDespatch.CurrentCell.ColumnIndex == 4)
            //    {
            //        WeightCalNew();
            //    }
            //    if (GrdDespatch.CurrentCell.ColumnIndex == 8)
            //    {
            //        string LayoutNo = "", itemcode = "";
            //        LayoutNo = GrdDespatch.CurrentRow.Cells["LayoutNo"].Value.ToString();
            //        itemcode = GrdDespatch.CurrentRow.Cells["ItemCode"].Value.ToString();
            //        int RowCount = GrdDespatch.CurrentCell.RowIndex;
            //        int RowCount1 = GrdDespatch.Rows.Count;

            //        if (RowCount1 > 1)
            //        {
            //            for (int i = 0; i < GrdDespatch.Rows.Count - 1; i++)
            //            {
            //                if (RowCount != i)
            //                {
            //                    if (LayoutNo == Convert.ToString(GrdDespatch.Rows[i].Cells["LayoutNo"].Value) && itemcode == Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value))
            //                    {
            //                        MessageBox.Show("This LayOut No & Item Already Exist", SW.strCompanyName);
            //                        GrdDespatch.CurrentRow.Cells["LayoutNo"].Value = "";
            //                        return;
            //                    }
            //                }
            //            }
            //        }
            //    }
            //}

            
        }

        public bool SWGridCheckReaptedRowTwo(DataGridView Grd, String strdata, String strdata1, String intcolumn0, String intcolumn1)
        {
            bool retchk = true;
            int i = 0;
            int j = 0;
            j = Grd.RowCount;

            if (j > 1)
            {
                for (i = 0; i <= j - 1; i++)
                {
                    if (strdata == intcolumn0)
                    {
                        if (strdata1 == intcolumn1)
                        {
                            retchk = false;
                            break;
                        }
                    }
                }
            }
            return retchk;
        }





        private void DisplayInnerTable(String LayoutNo)
        {
            DtData5.Rows.Clear();
            DtData6.Rows.Clear();
            DataTable DS = new DataTable();
            DataTable DS1 = new DataTable();
            DS = BL.SelectShearingLayout(LayoutNo, "SelectShearing", TxtAccYear.Text);
            DS1 = BL.SelectShearingLayout(LayoutNo, "SelectDt", TxtAccYear.Text);
            //DS = BL.SelectSCDcDS(SCGrnNo, "SelectShearingDt", "", "", "", "", "", "",Dtcheck);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i < DS.Rows.Count; i++)
                {
                    DRow5 = DtData5.NewRow();

                    DRow5["LayoutNo"] = DS.Rows[i]["LayoutNo"].ToString();
                    DRow5["ItemCode"] = DS.Rows[i]["ItemCode"].ToString();
                    //DRow5["ReceivedQty"] = DS.Rows[i]["ReceivedQty"].ToString();
                    DRow5["MaterialCode"] = DS.Rows[i]["MaterialCode"].ToString();
                    ////DRow5["MaterialName"] = SW.SWGet_Name("ItemName", "ViwItemAllDetails", "ItemCode", DS.Rows[i]["MaterialName"].ToString());
                   // DRow5["UOM"] = DS1.Rows[i]["UOM"].ToString();
                    DRow5["UOM"] = SW.SWGet_Name("UOM", "Tbl_ItemHd", "ItemCode", DS.Rows[i]["ItemCode"].ToString());                  
                    // DRow5["UOM"] = DS.Rows[i]["UOM"].ToString();
                    DRow5["ReqQty"] = DS.Rows[i]["Qty"].ToString();
                    DRow5["Length"] = DS.Rows[i]["Length"].ToString();
                    DRow5["Width"] = DS.Rows[i]["Width"].ToString();
                    DRow5["Thickness"] = DS.Rows[i]["Thickness"].ToString();
                    DRow5["Weight"] = DS.Rows[i]["Weight"].ToString();
                    DRow5["StockType"] = DS.Rows[i]["StockType"].ToString();
                    //DRow5["PoNo"] = DS.Rows[i]["PoNo"].ToString();
                    DRow5["RowNo"] = DS.Rows[i]["RowNo"].ToString();
                    DRow5["SLNO"] = DS.Rows[i]["SLNO"].ToString();

                    DtData5.Rows.Add(DRow5);
                }

            }

            DS = BL.SelectShearingLayout(LayoutNo, "SelectShearing1", TxtAccYear.Text);
            row = DS.Rows.Count;
            if (row > 0)
            {
                DataRow DRow5 = null;
                for (int i = 0; i <DS.Rows.Count; i++)
                {
                    DRow5 = DtData6.NewRow()          ;

                    DRow5["LayoutNo"] = DS.Rows[i]["LayoutNo"].ToString();
                    DRow5["ItemCode"] =DS.Rows[i]["ItemCode"].ToString();
                    DRow5["ScrapItemCode"] =DS.Rows[i]["ScrapItemCode"].ToString();
                    DRow5["ScrapWeight"] =DS.Rows[i]["ScrapWeight"].ToString();
                    DRow5["Deviation"] =DS.Rows[i]["Deviation"].ToString();
                    DRow5["ComponentWeight"] =DS.Rows[i]["ComponentWeight"].ToString();
                    DRow5["CutBitWeight"] =DS.Rows[i]["CutBitWeight"].ToString();
                    DRow5["ScrapPer"] =DS.Rows[i]["ScrapPer"].ToString();
                    DRow5["TotalWeight"] =DS.Rows[i]["TotalWeight"].ToString();
                    DRow5["PType"] =DS.Rows[i]["PType"].ToString();
                    DtData6.Rows.Add(DRow5);
                }

            }
        }
        private bool CheckInner()
        {
            bool Chk = true;
            for (int i = 0; i < GrdDespatch.Rows.Count-1; i++)
            {
                string ItemCode = Convert.ToString(GrdDespatch.Rows[i].Cells["ItemCode"].Value);
                string LayoutNo = Convert.ToString(GrdDespatch.Rows[i].Cells["LayoutNo"].Value);
                if (DtData5.Rows.Count > 0)
                {
                    for (int j = 0; j < DtData5.Rows.Count; j++)
                    {
                        //if ((DtData5.Rows[j]["LayoutNo"].ToString() == TxtLocationCode.Text + TxtDesMemoNo.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[j]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.Rows[i].Cells["itemCode"].Value)) && (DtData5.Rows[j]["LayoutNo"].ToString() == Convert.ToString(GrdDespatch.Rows[i].Cells["LayOutNo"].Value)))
                        //{
                        if ((DtData5.Rows[j]["LayoutNo"].ToString() == TxtLayoutNoMain.Text + "/" + TxtAccYear.Text.Trim()) && (DtData5.Rows[j]["ItemCode"].ToString() == Convert.ToString(GrdDespatch.Rows[i].Cells["itemCode"].Value)) && (DtData5.Rows[j]["LayoutNo"].ToString() == Convert.ToString(GrdDespatch.Rows[i].Cells["LayOutNo"].Value)))
                        {
                            Chk = true;
                           // return Chk;
                        }
                        else
                        {
                            MessageBox.Show("Plese Give the Requested Item  for "+" " + GrdDespatch.Rows[i].Cells["itemCode"].Value.ToString(), SW.strCompanyName);
                            Chk = false;
                            return Chk;

                        }
                    }

                }
                else
                {
                    MessageBox.Show("Plese Give the Requested Item  for " + " " + GrdDespatch.Rows[i].Cells["itemCode"].Value.ToString(), SW.strCompanyName);
                    Chk = false;
                    return Chk;
                }
            }
            return Chk;
        }

        private void GrdIssueItem_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdIssueItem_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdIssueItem);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdFillGrid_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdFillGrid);
        }

        private void FrmShearingLayout_Load_1(object sender, EventArgs e)
        {
            try
            {
                if (PopUp == "")
                {
                    SW.SWGridColor(GrdDespatch);
                    //SW.SWGridColor(GrdIssue);
                    //SW.SWGridColor(GrdOperation);
                    SW.SWGridColor(GrdFillGrid);
                    SW.SWRowHeaderNo(GrdFillGrid);
                    //TxtLocationCode.Focus();
                    GrdDespatch.Enabled = true;
                    //DTP1.Value = DateTime.Now;
                    //DTP2.Value = DateTime.Now;
                    //DTP3.Value = DateTime.Now;
                    SW.SWRowHeaderNo(GrdDespatch);
                    //SW.SWRowHeaderNo(GrdIssue);
                    SW.SWRowHeaderNo(GrdIssueItem);
                    SW.SWRowHeaderNo(GrdIssueItem);
                    SW.SWGridColor(GrdFillGrid);
                    //CmbLocationType.Text = "Inhouse Location";
                    SW.SWFormButtonStatus(this, "");

                    SW.SetFunctionalrights("Production", "Shearing Layout");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    DtData1 = new DataTable();
                    DtData1.Columns.Add("LayoutNo", typeof(String));
                    //DtData1.Columns.Add("JobCardNo", typeof(String));
                    DtData1.Columns.Add("ItemCode", typeof(String));
                    DtData1.Columns.Add("GroupCode", typeof(String));
                    DtData1.Columns.Add("IssueItemCode", typeof(String));
                    DtData1.Columns.Add("IssueItemName", typeof(String));
                    DtData1.Columns.Add("Norms", typeof(String));
                    DtData1.Columns.Add("IssueType", typeof(String));
                    DtData1.Columns.Add("JobPndQuantity", typeof(String));
                    DtData1.Columns.Add("IssueQuantity", typeof(String));
                    DtData1.Columns.Add("Uom", typeof(String));
                    DtData1.Columns.Add("ExpectedQty", typeof(String));
                    DtData1.Columns.Add("SINo", typeof(int));
                    DtData1.Columns.Add("RowNo", typeof(int));
                    DtData1.Columns.Add("Scrap", typeof(String));
                    DtData1.Columns.Add("Rate", typeof(String));
                    DtData1.Columns.Add("Amount", typeof(String));

                    DtData2 = new DataTable();
                    DtData2.Columns.Add("LayoutNo", typeof(String));
                    //DtData2.Columns.Add("JobCardNo", typeof(String));
                    DtData2.Columns.Add("ItemCode", typeof(String));
                    DtData2.Columns.Add("OperationCode", typeof(String));
                    DtData2.Columns.Add("OperationName", typeof(String));
                    DtData2.Columns.Add("Rate", typeof(String));
                    DtData2.Columns.Add("SINO", typeof(int));
                    DtData2.Columns.Add("RowNo", typeof(int));

                    DtData5.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("ReceivedQty", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("UOM", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("ReqQty", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Length", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Width", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Thickness", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("Weight", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("StockType", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("PoNo", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("SLNO", typeof(string)));
                    DtData5.Columns.Add(new DataColumn("RowNo", typeof(string)));

                    DtData6.Columns.Add(new DataColumn("LayoutNo", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ScrapItemCode", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("Deviation", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ComponentWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("CutBitWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("ScrapPer", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("TotalWeight", typeof(string)));
                    DtData6.Columns.Add(new DataColumn("PType", typeof(string)));


                    DtPOcheck = new DataTable();
                    DtPOcheck.Columns.Add(new DataColumn("PONO", typeof(string)));
                    DtPOcheck.Columns.Add(new DataColumn("ItemCode", typeof(string)));
                    DtPOcheck.Columns.Add(new DataColumn("DcQty", typeof(double)));

                    //CmbDcType.Text = "With JobCard";
                    //TxtDesMemoDate.Enabled = true;
                    //TxtDesMemoDate.ReadOnly = false;
                    //TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));
                    //TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                    //{
                    //    TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                    //}
                    //CmbDcType.Text = "General";
                    CodeGen();
                    //FillGrid();
                    CmbStatus.Text = "";
                }
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void GrpBox1_Enter(object sender, EventArgs e)
        {

        }

        private void TxtLayoutNoMain_KeyPress(object sender, KeyPressEventArgs e)
        {
            //SW.SWNumeric(TxtLayoutNoMain.Text, e);
        }

        private void TxtDeviation_TextChanged(object sender, EventArgs e)
        {
            if (TxtDeviation.Text != "")
            {
                String Weight = TxtshearWeight.Text;
                String Deviation = "0.00000";
                Double DEV = 0.00;
                if (Weight == "")
                {
                    Weight = "0.00000";
                }
                if (Convert.ToDouble(Weight) > 0.00)
                {
                    Deviation = TxtDeviation.Text;
                    if (Deviation == "")
                    {
                        Deviation = "0.00";
                    }
                    if (Convert.ToDouble(Deviation) > 0)
                    {
                        DEV = (Convert.ToDouble(Weight) * 0.3) / 100;
                    }

                }
                if (Convert.ToDouble(Deviation) > DEV)
                {
                    MessageBox.Show("0.3 % of Total Input Weight is " + DEV + "  More than this Weight not allowed");
                    TxtDeviation.Text = "0.00";

                }

            }
        }

        private void GrdIssueItem_Enter(object sender, EventArgs e)
        {

        }

        private void GrdIssueItem_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
            {
                if (GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdIssueItem.CurrentRow.Cells[7].Value = TxtThickness.Text;
                }
            }

            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != null)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Component")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                }
            }
        }

        private void GrdIssueItem_Leave(object sender, EventArgs e)
        {
            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
            {
                if (GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdIssueItem.CurrentRow.Cells[7].Value = TxtThickness.Text;
                }
            }
        }

        private void GrdIssueItem_CellLeave(object sender, DataGridViewCellEventArgs e)
        {

            if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
            {
                if (GrdIssueItem.CurrentCell.ColumnIndex == 5 || GrdIssueItem.CurrentCell.ColumnIndex == 6 || GrdIssueItem.CurrentCell.ColumnIndex == 7 || GrdIssueItem.CurrentCell.ColumnIndex == 0)
                {
                    GrdIssueItem.CurrentRow.Cells[7].Value = TxtThickness.Text;
                }
            }

            if (GrdIssueItem.CurrentCell.ColumnIndex == 0)
            {
                if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != "" && Convert.ToString(GrdIssueItem.CurrentRow.Cells[1].Value) != null)
                {
                    if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Component")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = true;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                    else if (Convert.ToString(GrdIssueItem.CurrentRow.Cells[0].Value) == "Cut Bit")
                    {
                        GrdIssueItem.CurrentRow.Cells[5].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[6].ReadOnly = false;
                        GrdIssueItem.CurrentRow.Cells[7].ReadOnly = true;
                    }
                }
            }
        }


        private void RecalculateCutBitWeight()
        {
            decimal mainWeight = 0;
            decimal componentTotal = 0;
            int cutBitRowIndex = -1;

            int typeCol = 0;
            int weightCol = 8;
            int despatchCol = 18; // 18th column (0-based)

            // MAIN WEIGHT from GrdDespatch
            if (GrdDespatch.CurrentRow != null)
            {
                decimal.TryParse(
                    Convert.ToString(
                        GrdDespatch.CurrentRow.Cells[despatchCol].Value),
                    out mainWeight);
            }

            // SUM all component rows
            foreach (DataGridViewRow row in GrdIssueItem.Rows)
            {
                if (row.IsNewRow) continue;

                string type = Convert.ToString(row.Cells[typeCol].Value);

                if (type == "Component")
                {
                    decimal w = 0;
                    decimal.TryParse(
                        Convert.ToString(row.Cells[weightCol].Value),
                        out w);

                    componentTotal += w;
                }
                else if (type == "Cut Bit")
                {
                    cutBitRowIndex = row.Index;
                }
            }

            // CALCULATE CUT BIT
            decimal cutBitWeight = mainWeight - componentTotal;
            if (cutBitWeight < 0) cutBitWeight = 0;

            // FILL CUT BIT ROW
            if (cutBitRowIndex >= 0)
            {
                GrdIssueItem.Rows[cutBitRowIndex]
                    .Cells[weightCol].Value = cutBitWeight;
            }
        }



        private void GrdIssueItem_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            //if (e.RowIndex < 0) return;

            //string type = Convert.ToString(
            //    GrdIssueItem.Rows[e.RowIndex].Cells[0].Value);

            //int weightCol = 8; // Component weight column
            //int despatchCol = 18; // 18th column (0-based)

            //// Capture Component weight
            //if (type == "Component")
            //{
            //    decimal.TryParse(
            //        Convert.ToString(GrdIssueItem.Rows[e.RowIndex].Cells[weightCol].Value),
            //        out componentWeight);
            //}

            //// Subtract when Cut Bit selected
            //if (type == "Cut Bit")
            //{
            //    if (GrdDespatch.CurrentRow == null) return;

            //decimal.TryParse(
            //    Convert.ToString(GrdDespatch.Rows[GrdDespatch.CurrentRow.Index]
            //        .Cells[despatchCol].Value),
            //    out despatchWeight);

            //    decimal result = despatchWeight-componentWeight;

            //    // Store result wherever you want (example: Cut Bit weight column)
            //    GrdIssueItem.Rows[e.RowIndex].Cells[weightCol].Value =
            //        result.ToString("0.0000");
            //}
            if (e.RowIndex < 0) return;
            RecalculateCutBitWeight();
        }

        private void GrdIssueItem_CurrentCellDirtyStateChanged(object sender, EventArgs e)
        {

            if (GrdIssueItem.IsCurrentCellDirty)
            {
                GrdIssueItem.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }
        

    }
}