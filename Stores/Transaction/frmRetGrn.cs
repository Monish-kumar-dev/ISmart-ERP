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
    public partial class frmRetGrn : Form
    {
        SWOTCommon SW = new SWOTCommon();      
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int IncNo;
       
        public frmRetGrn()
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
      
        private void frmRetGrn_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Stores", "Returnable GRN");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWGridColor(GrdRetGrn);
                SW.SWGridColor(GrdOperation);
                SW.SWRowHeaderNo(GrdOperation);
                DTP1.Value = DateTime.Now;
                CmbRetGrn.Text = "Against GRN";
                GrdRetGrn.Enabled = true;
                SW.SWRowHeaderNo(GrdRetGrn);
                SW.SWFormButtonStatus(this, "");
                CodeGen();
            }
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }

        private void FillGrid()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectRetGrn(MdlAuto.StrAccYear,"Fill");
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


            //int row = DS.Tables[0].Rows.Count;in
            //if (row>0)
            //{
            //    for(int i=0;i<row;i++)
            //    {
            //        GrdOperation.Rows.Add();
            //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
            //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
            //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
            //    }
            //}
        }
        private void FillGrid1()
        {
            //GrdOperation.Rows.Clear();
            DataSet DS = new DataSet();
            DS = BL.SelectRetGrn(MdlAuto.StrAccYear, "ShowFill");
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

           
        }
        
        private void frmRetGrn_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception Ex)
            {
                MessageBox.Show(Ex.Message.ToString());
            }
        }
        
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                //IncNo = SW.SWGetMaxCode("Tbl_RetGrnHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                IncNo = SW.SWGetMaxCode("Tbl_RetGrnHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocCode.Text);
                TxtGrnNo.Text = "RG" + Convert.ToString(String.Format("{0:D5}", IncNo));
                TxtGrnDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());

                if (SW.SWValidateDate(Convert.ToDateTime(TxtGrnDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtGrnDate.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                }
                txtSecurityNo.Focus();
                
            }
        }
       
        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("GrnNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetDcNo", typeof(String)));
            DtData.Columns.Add(new DataColumn("RetDcDate", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(String)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(String)));
            DtData.Columns.Add(new DataColumn("PndQty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(Double)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(String)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("ServicePO", typeof(String)));
            DtData.Columns.Add(new DataColumn("Returnable", typeof(double)));
            DtData.Columns.Add(new DataColumn("Jobcardno", typeof(String)));

            for (int i = 0; i < GrdRetGrn.RowCount - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["GrnNo"] = Convert.ToString(TxtLocCode.Text + "" + TxtGrnNo.Text + '/' + TxtAccYear.Text);
                DRow["RetDcNo"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[0].Value);
                DRow["RetDcDate"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[1].Value);
                DRow["ItemCode"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[2].Value);
                DRow["ItemName"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[4].Value);
                DRow["PndQty"] = Convert.ToDouble(GrdRetGrn.Rows[i].Cells[6].Value);
                DRow["Qty"] = Convert.ToDouble(GrdRetGrn.Rows[i].Cells[7].Value);
                DRow["Uom"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[8].Value);
                DRow["Returnable"] = Convert.ToDouble(GrdRetGrn.Rows[i].Cells[9].Value);
                DRow["Remarks"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[13].Value);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DRow["Rate"] = Convert.ToDouble(GrdRetGrn.Rows[i].Cells[10].Value);
                DRow["Amount"] = Convert.ToDouble(GrdRetGrn.Rows[i].Cells[11].Value);
                DRow["ServicePO"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[12].Value);
                DRow["Jobcardno"] = Convert.ToString(GrdRetGrn.Rows[i].Cells[14].Value);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.RetGrn(Convert.ToString(TxtLocCode.Text + "" + TxtGrnNo.Text + "/" + TxtAccYear.Text), TxtGrnDate.Text, TxtAccYear.Text, Convert.ToString(IncNo), TxtRetDcNo.Text, TxtRetDcDate.Text, TxtPartyCode.Text, 
            TxtPartyName.Text,TxtReffNo.Text, TxtReffDate.Text, TxtRemarks.Text, SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, TxtLocCode.Text, txtSecurityNo.Text, txtSecurityDt.Text, TxtBillNo.Text,TxtBillDate.Text,CmbRetGrn.Text);
           
            ErrorResult = BL.checkErrorinDatatable(DtInsert);            
            if (ErrorResult == "No Error")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                GrdRetGrn.Rows.Clear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Stores", "Returnable GRN");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                CodeGen();
                CmbRetGrn.Text = "Against GRN";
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
                    case "RetGrn":
                        SW.SWComSearch("select GrnNo,SupplierCode,SupplierName from Tbl_RetGrnHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'", "RetGrn", "GrnNo", "SupplierCode", this, "where", "GRN No", "Party Code", "Desc", "SupplierName", "Party Name", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Returndc":
                        SW.SWComSearch("select distinct a.DcNo,a.DcDate,a.ItemCode,a.ItemName,a.Uom,a.qty,a.jobcardno from ViwRetGrnPnd a  where a.LocationCode='" + TxtLocCode.Text + "'  and a.SupplierCode='" + TxtPartyCode.Text + "' and  a.InwardNo='" + txtSecurityNo.Text + "'  and a.DcDate<=convert(datetime,'" + MdlAuto.StrAccFinalDate + "',103)", "Returndc", "a.DcNo", "a.DcDate", this, "Where", "Returnable DC No", "Returnable DC Date", "Desc", "a.ItemCode", "Part Code", "a.ItemName", "Part Name", "a.Uom", "Uom", "a.qty", "Qty", "a.jobcardno", "jobcardNo", "", 0, "");
                        break;

                    case "ServicePO":
                        SW.SWComSearch("select distinct a.ServicePoNo,b.Rate from Tbl_ServicePOHd a,Tbl_ServicePODt b where a.ServicePoNo=b.ServicePoNo and a.SupCode ='" + TxtPartyCode.Text + "' ", "ServicePO", "a.ServicePoNo", "b.Rate", this, "where", "Service PoNo", "Rate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        // SW.SWComSearch("select distinct ServicePoNo,SupCode from Tbl_ServicePOHd   where Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' , "ServicePoNo", "SupCode", "", this, "Where", "ServicePoNo", "SupCode ", "Desc", "a.SupplierCode", "Party Code", "a.SupplierName", "Party Name", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Location":
                        SW.SWComSearch("SELECT distinct A.LocationCode ,B.LocationName FROM UserLocation A JOIN Tbl_Location B ON A.LocationCode = B.LocationCode WHERE A.UserName= '" + MdlAuto.StrUserName + "'", "Location", "A.LocationCode", "B.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "GateInward":
                        if (CmbRetGrn.Text == "Against DC")
                        {
                            SW.SWComSearch(" SELECT a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate FROM ViwPndGateInward A,ViwRetGrnPnd B WHERE  A.InwardNo=B.InwardNo AND A.VendorCode=B.SupplierCode AND a.LocationCode='" + TxtLocCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "' and VendorType in('Returnable GRN')  ", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
                           
                           // SW.SWComSearch("select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where a.LocationCode='" + TxtLocCode.Text + "' and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'  and a.VendorCode in(select distinct SupplierCode  from ViwRetGrnPnd) and VendorType in('Returnable GRN') ", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
                        }
                        else if (CmbRetGrn.Text == "Against GRN")
                        {
                            SW.SWComSearch("select  a.InwardNo,a.InwardDate,a.VendorName,a.DCNo,a.DCDate,a.BillNo,a.BillDate  from ViwPndGateInward a where a.LocationCode='" + TxtLocCode.Text + "'  and  a.Accyear='" + SWOT_MFG.MdlAuto.StrAccYearNew + "'  and VType='Against GRN' ", "GateInward", "a.InwardNo", "a.InwardDate", this, "where", "Inward No", "Inward Date", "Desc", "a.VendorName", "Vendor Name", "a.DcNo", "Dc No", "a.DcDate", "DC Date", "a.BillNo", "Bill No", "a.BillDate", "Bill Date", "", 0, "");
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
                    case "RetGrn":
                        TxtSGrnNo.Text = FrmView.listvar;
                        break;

                    case "Location":
                        TxtLocCode.Text = FrmView.listvar;
                        TxtLocName.Text = FrmView.ListSubVar;
                        break;

                    case "GateInward":
                        txtSecurityNo.Text = FrmView.listvar;
                        txtSecurityDt.Text = Convert.ToDateTime(FrmView.ListSubVar).ToString("dd/MM/yyyy");
                        TxtPartyCode.Text = SW.SWGet_Name("VendorCode", "Tbl_GateInward", "InwardNo", FrmView.listvar);
                        TxtPartyName.Text = FrmView.ListSubVar1;
                        TxtReffNo.Text = FrmView.ListSubVar2;
                        if (FrmView.ListSubVar3 == "")
                        {
                            TxtReffDate.Text = "";
                        }
                        else
                        {
                            TxtReffDate.Text = Convert.ToDateTime(FrmView.ListSubVar3).ToString("dd/MM/yyyy");
                        }
                        TxtBillNo.Text = FrmView.ListSubVar4;
                        if (FrmView.ListSubVar5 == "")
                        {
                            TxtBillDate.Text = "";
                        }
                        else
                        {
                            TxtBillDate.Text = Convert.ToDateTime(FrmView.ListSubVar5).ToString("dd/MM/yyyy");
                        }
                        TxtRetDcNo.Clear();
                        TxtRetDcDate.Clear();
                        GrdRetGrn.Rows.Clear();
                        if (CmbRetGrn.Text == "Against GRN")
                        {
                             DataSet DSM = new DataSet();
                             DSM = BL.SelectRetGrn(txtSecurityNo.Text, "GateIn");
                          int row2 = DSM.Tables[0].Rows.Count;
                          if (row2 > 0)
                          {
                              for (int i = 0; i < row2; i++)
                              {
                                  GrdRetGrn.Rows.Add();
                                  GrdRetGrn.Rows[i].Cells[2].Value = DSM.Tables[0].Rows[i]["ItemCode"].ToString();
                                  GrdRetGrn.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "viwitemallDetails", "Itemcode", DSM.Tables[0].Rows[i]["ItemCode"].ToString());
                                  GrdRetGrn.Rows[i].Cells[4].Value = SW.SWGet_Name("ItemName", "viwitemallDetails", "Itemcode", DSM.Tables[0].Rows[i]["ItemCode"].ToString());
                                  GrdRetGrn.Rows[i].Cells[5].Value = "";
                                  GrdRetGrn.Rows[i].Cells[6].Value = DSM.Tables[0].Rows[i]["inwardQty"].ToString();
                                  GrdRetGrn.Rows[i].Cells[7].Value = DSM.Tables[0].Rows[i]["inwardQty"].ToString();
                                  GrdRetGrn.Rows[i].Cells[8].Value = SW.SWGet_Name("Uom", "viwitemallDetails", "Itemcode", DSM.Tables[0].Rows[i]["ItemCode"].ToString());
                                  GrdRetGrn.Rows[i].Cells[9].Selected = false;

                                  GrdRetGrn.CurrentCell = GrdRetGrn.Rows[i].Cells[9];
                              }
                          }
                        }
                        else
                        {
                            TxtRetDcNo.Focus();
                        }
                        break;


                        case "ServicePO":
                        //int RowCount = GrdRetGrn.RowCount;
                        //DataSet DS1 = new DataSet();
                        //SqlConnection con1;
                        //String StrSql1;
                        //con1 = SW.SwotConnection();
                        //StrSql1 = "select b.ServiceCode from Tbl_ServicePOHd a,Tbl_ServicePODt b where a.ServicePoNo=b.ServicePoNo ";
                        //SqlDataAdapter SDA1 = new SqlDataAdapter(StrSql1, con1);
                        //SDA1.Fill(DS1, "Tbl_ServicePODt");
                        //con1.Close();
                      //  int rows = DS1.Tables[0].Rows.Count;
                        int RowCountG1 = GrdRetGrn.RowCount;
                        if ((GrdRetGrn.CurrentCell.RowIndex + 1) == RowCountG1)
                        {
                            GrdRetGrn.Rows[RowCountG1 - 1].Cells[12].Value = FrmView.listvar;
                            GrdRetGrn.Rows[RowCountG1 - 1].Cells[10].Value = FrmView.ListSubVar;

                        }
                        else
                        {
                            GrdRetGrn.CurrentRow.Cells[12].Value = FrmView.listvar;
                            GrdRetGrn.CurrentRow.Cells[10].Value = FrmView.ListSubVar;

                        }
                            break;


                        case "Returndc":

                      
                            int RowCount = GrdRetGrn.RowCount;
                            if ((GrdRetGrn.CurrentCell.RowIndex + 1) == RowCount)
                        {
                            if (SW.SWGridCheckReaptedThree(GrdRetGrn, FrmView.listvar, FrmView.ListSubVar1, FrmView.ListSubVar5, 0, 2,13))
                            {
                                RowCount = GrdRetGrn.RowCount;
                                GrdRetGrn.Rows.Add();
                                GrdRetGrn.Rows[RowCount - 1].Cells[0].Value = FrmView.listvar;
                                GrdRetGrn.Rows[RowCount - 1].Cells[1].Value = FrmView.ListSubVar;
                                GrdRetGrn.Rows[RowCount - 1].Cells[2].Value = FrmView.ListSubVar1;
                                GrdRetGrn.Rows[RowCount - 1].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "viwitemallDetails", "Itemcode", FrmView.ListSubVar1);
                                GrdRetGrn.Rows[RowCount - 1].Cells[4].Value = FrmView.ListSubVar2;
                                GrdRetGrn.Rows[RowCount - 1].Cells[8].Value = FrmView.ListSubVar3;
                                GrdRetGrn.Rows[RowCount - 1].Cells[6].Value = FrmView.ListSubVar4;
                                GrdRetGrn.Rows[RowCount - 1].Cells[7].Value = FrmView.ListSubVar4;
                                GrdRetGrn.Rows[RowCount - 1].Cells[14].Value = FrmView.ListSubVar5;
                                
                           
                            }
                            else
                            {
                                MessageBox.Show("This  Item Code are Already Exist", SW.strCompanyName);
                            }
                        }
                        else
                        {
                            if (SW.SWGridCheckReaptedThree(GrdRetGrn, FrmView.listvar, FrmView.ListSubVar1, FrmView.ListSubVar5, 0, 2, 13))
                            {
                                GrdRetGrn.CurrentRow.Cells[0].Value = FrmView.listvar;
                                GrdRetGrn.CurrentRow.Cells[1].Value = FrmView.ListSubVar;
                                GrdRetGrn.CurrentRow.Cells[2].Value = FrmView.ListSubVar1;
                                GrdRetGrn.CurrentRow.Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "viwitemallDetails", "Itemcode", FrmView.ListSubVar1);
                                GrdRetGrn.CurrentRow.Cells[4].Value = FrmView.ListSubVar2;
                                GrdRetGrn.CurrentRow.Cells[8].Value = FrmView.ListSubVar3;
                                GrdRetGrn.CurrentRow.Cells[6].Value = FrmView.ListSubVar4;
                                GrdRetGrn.CurrentRow.Cells[7].Value = FrmView.ListSubVar4;
                                GrdRetGrn.CurrentRow.Cells[14].Value = FrmView.ListSubVar5;                                
                                //GrdRetGrn.CurrentRow.Cells[8].Selected = true;
                                //GrdRetGrn.CurrentCell = GrdRetGrn.CurrentRow.Cells[8];
                            }
                            else
                            {
                                MessageBox.Show("This Item Code are Already Exist", SW.strCompanyName);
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
        
        public void DisplayHeaderTable(String GrnNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectRetGrn(GrnNo, "SelectHd");                             
                if(DS.Tables[0].Rows.Count>0)
                {
                    TxtAccYear.Text = DS.Tables[0].Rows[0]["AccYear"].ToString();
                    TxtRetDcNo.Text = DS.Tables[0].Rows[0]["RetDcNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["RetDcDate"]) == "")
                    {
                        TxtRetDcDate.Text = "";
                    }
                    else
                    {
                        TxtRetDcDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["RetDcDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(DS.Tables[0].Rows[0]["GrnDate"]) == "")
                    {
                        TxtGrnDate.Text = "";
                    }
                    else
                    {
                        TxtGrnDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["GrnDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    TxtPartyCode.Text = DS.Tables[0].Rows[0]["SupplierCode"].ToString();
                    TxtPartyName.Text = DS.Tables[0].Rows[0]["SupplierName"].ToString();
                    TxtReffNo.Text = DS.Tables[0].Rows[0]["ReffNo"].ToString();
                    if (Convert.ToString(DS.Tables[0].Rows[0]["ReffDate"]) == "")
                    {
                        TxtReffDate.Text = "";
                    }
                    else
                    {
                        TxtReffDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["ReffDate"].ToString()).ToString("dd/MM/yyyy"));
                    }
                    TxtRemarks.Text = DS.Tables[0].Rows[0]["Remarks"].ToString();
                    TxtLocCode.Text = DS.Tables[0].Rows[0]["LocationCode"].ToString();
                    TxtLocName.Text = SW.SWGetTblFld("LocationName", "Tbl_Location", "LocationCode", TxtLocCode.Text, "", "", "", "");

                    CmbRetGrn.Text = DS.Tables[0].Rows[0]["GrnType"].ToString();
                    TxtBillNo.Text = DS.Tables[0].Rows[0]["BillNo"].ToString();
                    txtSecurityNo.Text = DS.Tables[0].Rows[0]["InwardNo"].ToString();
                    
                    if (Convert.ToString(DS.Tables[0].Rows[0]["BillDate"]) == "")
                    {
                        TxtBillDate.Text = "";
                    }
                    else
                    {
                        TxtBillDate.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["BillDate"].ToString()).ToString("dd/MM/yyyy"));
                    }

                    if (Convert.ToString(DS.Tables[0].Rows[0]["InwardDt"]) == "")
                    {
                        txtSecurityDt.Text = "";
                    }
                    else
                    {
                        txtSecurityDt.Text = (Convert.ToDateTime(DS.Tables[0].Rows[0]["InwardDt"].ToString()).ToString("dd/MM/yyyy"));
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        public void DisplayDtTable(String GrnNo)
        {
            try
            {
                DataSet DS = new DataSet();
                DS = BL.SelectRetGrn(GrnNo, "SelectDt"); 
                int row = DS.Tables[0].Rows.Count;
                if (row>0)
                {
                   for(int i=0;i<row;i++)
                    {
                        GrdRetGrn.Rows.Add();
                        GrdRetGrn.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["RetDcNo"].ToString();
                        GrdRetGrn.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["RetDcDate"].ToString();
                        GrdRetGrn.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["ItemCode"].ToString();
                        GrdRetGrn.Rows[i].Cells[3].Value = SW.SWGet_Name("CustomerPartNo", "viwitemallDetails", "Itemcode", DS.Tables[0].Rows[i]["ItemCode"].ToString());
                        GrdRetGrn.Rows[i].Cells[4].Value = DS.Tables[0].Rows[i]["ItemName"].ToString();
                        if (CmbRetGrn.Text != "Against GRN")
                        {
                            GrdRetGrn.Rows[i].Cells[5].Value = SW.SWGetTblFld("Purpose", "Tbl_RetDcDt", "ItemCode", DS.Tables[0].Rows[i]["ItemCode"].ToString(), "", "", "", "");
                        }
                        else
                        {
                            GrdRetGrn.Rows[i].Cells[5].Value = "";
                        }
                        GrdRetGrn.Rows[i].Cells[6].Value = DS.Tables[0].Rows[i]["PndQty"].ToString();
                        GrdRetGrn.Rows[i].Cells[7].Value = DS.Tables[0].Rows[i]["Qty"].ToString();
                        GrdRetGrn.Rows[i].Cells[8].Value = DS.Tables[0].Rows[i]["Uom"].ToString();                    
                        if (Convert.ToDouble(DS.Tables[0].Rows[i]["Returnable"]).ToString() == "1")
                        {
                            GrdRetGrn.Rows[i].Cells[9].Value = true;
                        }
                        else
                        {
                            GrdRetGrn.Rows[i].Cells[9].Value = false;
                        }
                        GrdRetGrn.Rows[i].Cells[10].Value = DS.Tables[0].Rows[i]["Rate"].ToString();
                        GrdRetGrn.Rows[i].Cells[11].Value = DS.Tables[0].Rows[i]["Amount"].ToString();
                        GrdRetGrn.Rows[i].Cells[13].Value = DS.Tables[0].Rows[i]["Remarks"].ToString();
                        GrdRetGrn.Rows[i].Cells[14].Value = DS.Tables[0].Rows[i]["Jobcardno"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtRetGrnNo_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtGrnNo.Text != "" && BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_RetGrnHd", "GrnNo", TxtGrnNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtGrnNo.Text = "";
                        TxtGrnNo.Focus();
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
        
        private void TxtRetGrnDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS2, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }            
        }
       
        private void TxtRetGrnDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {

                e.Handled = true;

                //int keyascii = 0;
                //keyascii = Convert.ToInt32(e.KeyChar);
                //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                //{
                //    if (SW.SWDateChar(keyascii) != 0)
                //    {
                //        e.Handled = true;
                //        SW.SWDate(keyascii, TxtGrnDate);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtRetGrnDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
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
       
        private void TxtRetDcNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("RetDc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtRetDcNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    SW.VisibleF1Hlp(TxtRetDcNo, LblHelp, 0);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        
        private void TxtRetDcNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RetDc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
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
       
        private void TxtRetDcNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RetDc");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRetDcNo_Leave(object sender, EventArgs e)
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
       
        private void TxtRetDcDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(LblS4, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            
        }
       
        private void TxtRetDcDate_KeyPress(object sender, KeyPressEventArgs e)
        {


            try
            {

                e.Handled = true;
                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWDate(keyascii, TxtRetDcDate);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtRetDcDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtRetDcDate.Text.Length < 10)
                {
                    SW.IsDate(TxtRetDcDate.Text);
                    TxtRetDcDate.Clear();
                    TxtRetDcDate.Focus();
                }
                else if (TxtRetDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Returnable DC Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtRetDcDate.Text), "GRN Date") == false)
                    {
                        TxtRetDcDate.Text = "";
                        TxtRetDcDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtPartyCode_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtPartyName_KeyPress(object sender, KeyPressEventArgs e)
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
       
        private void TxtReffDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(DTP3, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            
        }
      
        private void TxtReffDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                e.Handled = true;

                    //int keyascii = 0;
                    //keyascii = Convert.ToInt32(e.KeyChar);
                    //if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                    //{
                    //    if (SW.SWDateChar(keyascii) != 0)
                    //    {
                    //        e.Handled = true;
                    //        SW.SWDate(keyascii, TxtReffDate);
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void TxtReffDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtReffDate.Text.Length < 10)
                {
                    SW.IsDate(TxtReffDate.Text);
                    TxtReffDate.Clear();
                    TxtReffDate.Focus();
                }
                else if (TxtReffDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Reference Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtReffDate.Text), "GRN Date") == false)
                    {
                        TxtReffDate.Text = "";
                        TxtReffDate.Focus();
                    }
                }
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
                TxtGrnDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void DTP2_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtRetDcDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtReffDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
                     
        private void GrdRetGrn_CellEnter(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblInsRow.Visible = true;
                if (GrdRetGrn.CurrentCell.ColumnIndex == 6 || GrdRetGrn.CurrentCell.ColumnIndex == 7)
                {
                    Double PndQty, Qty;
                    PndQty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[6].Value);
                    Qty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[7].Value);
                    if (PndQty < Qty)
                    {
                        MessageBox.Show("Quantity should not be greater than Pending Quantity", SW.strCompanyName);
                        GrdRetGrn.CurrentRow.Cells[7].Value = 0.00;
                    }
                }
                //if (GrdRetGrn.CurrentCell.ColumnIndex == 7 || GrdRetGrn.CurrentCell.ColumnIndex == 8)
                //{
                //    CalAmount();
                //}
                if (GrdRetGrn.RowCount > 1)
                {
                    LblDelRow.Visible = true;
                }

                else
                {
                    LblDelRow.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
      
        private void GrdRetGrn_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            try
            {
                LblInsRow.Visible = false;
                if (GrdRetGrn.CurrentCell.ColumnIndex == 6 || GrdRetGrn.CurrentCell.ColumnIndex == 7)
                {
                    Double PndQty, Qty;
                    PndQty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[6].Value);
                    Qty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[7].Value);
                    if (PndQty < Qty)
                    {
                        MessageBox.Show("Quantity should not be greater than Pending Quantity", SW.strCompanyName);
                        GrdRetGrn.CurrentRow.Cells[7].Value = 0.00;
                    }
                }
                //if (GrdRetGrn.CurrentCell.ColumnIndex == 7 || GrdRetGrn.CurrentCell.ColumnIndex == 8)
                //{
                //    CalAmount();
                //}
                LblDelRow.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
       
        private void GrdRetGrn_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.F1)
                {
                    if (GrdRetGrn.CurrentCell.ColumnIndex == 0)
                    {
                        Callsearch("Returndc");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                        FrmV.Show(this);
                    }
                    else if (GrdRetGrn.CurrentCell.ColumnIndex == 9)
                    {
                        Callsearch("ServicePO");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                        FrmV.Show(this);
                    }
                    

                }


                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdRetGrn, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {
                    if (GrdRetGrn.RowCount > 1)
                    {
                        SW.STRowDelete(GrdRetGrn);
                    }
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdRetGrn.Rows.Insert(GrdRetGrn.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdRetGrn);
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

        private void TxtPartyCode_KeyDown(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    e.Handled = true;
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtPartyName_KeyDown(object sender, KeyEventArgs e)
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
       
        private void TxtReffNo_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtReffNo_KeyPress(object sender, KeyPressEventArgs e)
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

        private void GrdRetGrn_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                SW.SWRowHeaderNo(GrdRetGrn);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdRetGrn_Validated(object sender, EventArgs e)
        {
            try
            {
                Double PndQty, Qty;
                PndQty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[6].Value);
                Qty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[7].Value);
                if (PndQty < Qty)
                {
                    MessageBox.Show("Quantity should not be greater than Pending Quantity", SW.strCompanyName);
                    GrdRetGrn.CurrentRow.Cells[7].Value = 0.00;
                }
                //CalAmount();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void frmRetGrn_FormClosing(object sender, FormClosingEventArgs e)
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

                SW.SetFunctionalrights("Stores", "Returnable GRN");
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

        private void DTP2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtRetDcDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Returnable DC Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtRetDcDate.Text), "GRN Date") == false)
                    {
                        TxtRetDcDate.Text = "";
                        TxtRetDcDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtReffDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Reference Date", Convert.ToDateTime(TxtGrnDate.Text), Convert.ToDateTime(TxtReffDate.Text), "GRN Date") == false)
                    {
                        TxtReffDate.Text = "";
                        TxtReffDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CalAmount()
        {
            Double Qty, Rate;
            Qty = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[7].Value);
            Rate = Convert.ToDouble(GrdRetGrn.CurrentRow.Cells[10].Value);
            if (Rate > 0)
            {
                GrdRetGrn.CurrentRow.Cells[11].Value = Convert.ToDouble(Qty * Rate);
            }
            else
            {
                GrdRetGrn.CurrentRow.Cells[11].Value = 0.00;
            }
        }

        private void frmRetGrn_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "GeneralIssue", "MenuName", "Update", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsSales", "Parent", "GeneralIssue", "MenuName", "Delete", "Count", "2", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "0";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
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
                if (CmbRetGrn.Text == "Against DC")
                {
                    //if (TxtRetDcNo.Text == "")
                    //{
                    //    MessageBox.Show("Returnable DC No Should not Empty");
                    //    return;
                    //}

                }

                if (BtnSubmit.Text == "&Submit")
                {
                    if (SW.ChkRepeatData("Tbl_RetGrnHd", "GrnNo", TxtGrnNo.Text + "/" + TxtAccYear.Text))
                    {
                        StrAction = "Save";
                    }
                }
                else
                {

                    if (MdlAuto.StrUpate == "0")
                    {
                        MessageBox.Show("Update not allow", CompanyName);
                        StrAction = "Update";
                        return;
                    }

                    if (SW.ChkReverseData("Inspection No", "TBL_SUPPINSPHD", "InspNo", Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "ChkRetGRn", "1", "Supplier Inspection") == false)
                    {
                        StrAction = "Update";
                        return;

                    }
                    if (SW.ChkReverseData("Inspection No", "Tbl_CustInspHd", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "ChkRetGRn", "1", "Customer Inspection") == false)
                    {
                        StrAction = "Update";
                        return;

                    }

                    StrAction = "Update";
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWGridValidate(GrdRetGrn))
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {

                    SW.SetFunctionalrights("Stores", "Returnable GRN");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GrdRetGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    DTP1.Value = DateTime.Now;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
                    CodeGen(); 
                    FillGrid();
                    CmbRetGrn.Text = "Against GRN";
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
                FillGrid1();
                TxtSGrnNo.Focus();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);                
                MessageBox.Show(ex.Message.ToString());
            }           
        }

        private void TxtSGRNNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("RetGrn");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                FrmV.Show(this);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_Enter(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("RetGrn");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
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

        private void TxtSGRNNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("RetGrn");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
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

        private void TxtSGRNNo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                //GrdOperation.Rows.Clear();
                if (TxtSGrnNo.Text != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.SelectRetGrn(FrmView.listvar, "Textchanged");
                    GrdOperation.DataSource = DS.Tables[0];
                    //int row = DS.Tables[0].Rows.Count;
                    //if (row>0)
                    //{
                    //    for(int i=0;i<row;i++)
                    //    {
                    //        GrdOperation.Rows.Add();
                    //        GrdOperation.Rows[i].Cells[0].Value = DS.Tables[0].Rows[i]["GrnNo"].ToString();
                    //        GrdOperation.Rows[i].Cells[1].Value = DS.Tables[0].Rows[i]["SupplierCode"].ToString();
                    //        GrdOperation.Rows[i].Cells[2].Value = DS.Tables[0].Rows[i]["SupplierName"].ToString();
                    //    }
                    //}
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSGRNNo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblHelp1.Visible = false;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdOperation_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                if (Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value) != "" || Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value) != null)
                {

                    if (GrdOperation.CurrentCell.ColumnIndex == 3)
                    {
                        SW.SetFunctionalrights("Stores", "Returnable GRN");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        DisplayHeaderTable(Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value));
                        string sp = Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value);

                        TxtGrnNo.Text = Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value);
                       
                        string[] no = sp.Split('/');
                        TxtGrnNo.Text = no[0].Substring(Convert.ToInt32(TxtLocCode.Text.Length));
                        //TxtGrnNo.Text = no[0].Substring(no[0].Length - 5, 5);
                        TxtAccYear.Text = no[1];

                     
                        DisplayDtTable(Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value));
                        TbReturn.SelectedTab = Add;
                        SW.SWFormButtonStatus(this, "Update");
                        TbReturn.Focus();
                    }
                    else if (GrdOperation.CurrentCell.ColumnIndex == 4)
                    {
                        StrAction = "Delete";
                        SW.SetFunctionalrights("Stores", "Returnable GRN");


                        if (MdlAuto.StrDelete == "0")
                        {
                            MessageBox.Show("Delete not allowed", CompanyName);
                            return;
                        }

                        if (SW.ChkReverseData("Inspection No", "TBL_SUPPINSPHD", "GrnNo", Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "ChkRetGRn", "1", "Supplier Inspection"))
                        {
                            if (SW.ChkReverseData("Inspection No", "Tbl_CustInspHd", "GRNNo", Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "chkRetGrn", "1", "Customer Inspection"))
                            {
                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.DeleteRetGrn(Convert.ToString(GrdOperation.CurrentRow.Cells["GrnNo"].Value), "Delete");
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

        private void TbReturn_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbReturn.SelectedTab.Text == "Edit")
                {
                    GrdRetGrn.Rows.Clear();
                    SW.SWCntrlsClear(this);                   
                    StrAction = "Save";
                    FillGrid();                    
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");                   
                   
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GrdRetGrn.Rows.Clear();
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocCode, TxtLocName);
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

        private void TxtLocCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocCode_Enter(object sender, EventArgs e)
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

        private void TxtLocCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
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

        private void TxtLocCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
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

        private void TxtLocCode_Leave(object sender, EventArgs e)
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

        private void TxtLocCode_TextChanged(object sender, EventArgs e)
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

        private void TxtBillDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void txtSecurityNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                 
                if (BtnSubmit.Text == "&Submit")
                {
                    if (CmbRetGrn.Text != "")
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Choose the Type");
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSecurityNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (CmbRetGrn.Text != "")
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                        int keyCode = (int)Keys.F1;
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("GateInward");
                            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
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
                else
                {
                    MessageBox.Show("Choose the Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void txtSecurityNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (CmbRetGrn.Text != "")
                {
                    if ((BtnSubmit.Text == "&Submit") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("GateInward");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                        FrmV.Show(this);
                        e.Handled = true;
                    }
                    e.Handled = true;
                }
                else
                {
                    MessageBox.Show("Choose the Type");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGrnNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void GrdOperation_Sorted(object sender, EventArgs e)
        {
            SW.SWRowHeaderNo(GrdOperation);
        }

        private void CmbRetGrn_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbRetGrn.Text == "Against DC")
            {
                GrdRetGrn.Columns[7].ReadOnly = false;
                GrdRetGrn.Columns[9].Visible = false;
                GrdRetGrn.Columns[7].ReadOnly = false;
                GrdRetGrn.Columns[9].Visible = false;
                GrdRetGrn.Columns[0].Visible = true;
                GrdRetGrn.Columns[1].Visible = true;
                TxtRetDcNo.BackColor = Color.White;
                TxtRetDcNo.Enabled = true;
                
            }
            else if (CmbRetGrn.Text == "Against GRN")
            {
                GrdRetGrn.Columns[0].Visible = false;
                GrdRetGrn.Columns[1].Visible = false;
                GrdRetGrn.Columns[7].ReadOnly = true;
                GrdRetGrn.Columns[9].Visible = true;
                GrdRetGrn.Columns[10].Visible = false;
                GrdRetGrn.Columns[12].Visible = false;
                TxtRetDcNo.Enabled = false;
                TxtRetDcNo.BackColor = Color.LightGray;
            }
        }

        private void GrdRetGrn_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GrdRetGrn.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Returndc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                FrmV.Show(this);
            }
            if (GrdRetGrn.CurrentCell.ColumnIndex == 12)
            {
                Callsearch("ServicePO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                FrmV.Show(this);

            }
        }

        private void GrdRetGrn_DoubleClick(object sender, EventArgs e)
        {

            if (GrdRetGrn.CurrentCell.ColumnIndex == 0)
            {
                Callsearch("Returndc");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                FrmV.Show(this);
            }
            if (GrdRetGrn.CurrentCell.ColumnIndex == 12)
            {
                Callsearch("ServicePO");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "Returnable Grn");
                FrmV.Show(this);

            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void GrdRetGrn_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

    }
}