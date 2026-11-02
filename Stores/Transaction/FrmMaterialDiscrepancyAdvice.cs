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

namespace SWOT_MFG
{
    public partial class FrmMaterialDiscrepancyAdvice : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String StrAction, StrErrorResult, StrTmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";


        public FrmMaterialDiscrepancyAdvice()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPrepared.Text = MdlAuto.StrUserName;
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

        protected void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_MatdisAdviceHd", "Inc_No", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtAAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
                SqlConnection con;
                con = SW.SwotConnection();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select Max(Inc_No) IncNo from Tbl_MatdisAdviceHd where  AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' ", con);
                SDA.Fill(DS, "Tbl_MatdisAdviceHd");
                if (DS.Tables[0].Rows.Count > 0)
                {
                    if (DS.Tables[0].Rows[0]["IncNo"] == DBNull.Value)
                    {
                        IncNo = 1;
                    }
                    else
                    {
                        IncNo = Convert.ToInt32(DS.Tables[0].Rows[0]["IncNo"].ToString()) + 1;
                    }
                }
                TxtAEntryNo.Text = Convert.ToString(string.Format("{0:D5}", IncNo));
            }
        }

        public void Callsearch(string _strOpt)
        {
           // String StrSql, Where = "Where";
            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch(" Select distinct LocationCode,LocationName from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "PartType":
                    if (CmpPartyType.Text == "Supplier" || CmpPartyType.Text == "Subcontractor")
                    {
                        SW.SWComSearch("select PartyCode,PartyName from Tbl_VendorHd where PartyType='" + CmpPartyType.Text + "'", "PartType", "PartyCode", "PartyName", this, "where", "Party Code", "Party Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    else if (CmpPartyType.Text == "Customer")
                    {
                        SW.SWComSearch("select CustomerCode,CustomerName from Tbl_customerht where 1=1", "PartType", "CustomerCode", "CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    }
                    break;

                case "GRN":
                    if (CmpIssueType.Text == "Shortage")
                    {
                        if (CmpPartyType.Text == "Supplier")
                        {
                            SW.SWComSearch("SELECT GrnNo,GrnDate,MaterialCode,PndQty,DcNo,DcDate,stockqty from viewsuppliershortageload where PartyType='" + CmpPartyType.Text + "'and SupplierCode='" + TxtACustomerCode.Text + "' AND ShortageQty>0", "GRN", "GrnNo", "GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "MaterialCode", "Material Code", "PndQty", "Pending Qty", "DcNo", "Bill No", "DcDate", "Bill Date", "", "", "", 0, "");
                        }
                        else if (CmpPartyType.Text == "Subcontractor")
                        {
                            //  SW.SWComSearch("select * from viewgrnshortageload where PartyType='" + CmpPartyType.Text + "'and SubContCode='" + TxtACustomerCode.Text + "'  AND ShortageQty>0", "GRN", "SCGrnNo", "SCGrnDate", this, "where", "Grn No", "Grn Date", "Desc", "ItemCode", "Material Code", "RecQuantity", "Received Qty", "Uom", "Uom", "SCDcNo", "DcNo", "SCDcDate", "Dc Date", "", 0, "");
                            SW.SWComSearch("SELECT SCGrnNo,SCGrnDate,MaterialCode,RecQuantity,SCDcNo,SCDcDate,stockqty from viewgrnshortageload where PartyType='" + CmpPartyType.Text + "'and SubContCode='" + TxtACustomerCode.Text + "'AND ShortageQty>0", "GRN", "SCGrnNo", "SCGrnDate", this, "where", "Grn No", "Grn Date", "Desc", "MaterialCode", "Material Code", "RecQuantity", "Received Qty", "SCDcNo", "Bill No", "SCDcDate", "Bill Date", "", "", "", 0, "");
                        }
                        else if (CmpPartyType.Text == "Customer")
                        {
                            //SW.SWComSearch("select GrnNo,GrnDate,MaterialCode,ReceivedQty,Uom,DcNo,DcDate,stockqty from viewcustomershortageload where CustomerCode='" + TxtACustomerCode.Text + "'  AND ShortageQty>0", "GRN", "a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "b.ItemCode", "Material Code", "b.ReceivedQty", "Received Qty", "b.Uom", "Uom", "a.DcNo", "DcNo", "a.DcDate", "Dc Date", "", 0, "");
                            SW.SWComSearch("SELECT GrnNo,GrnDate,MaterialCode,ReceivedQty,DcNo,DcDate,stockqty from viewcustomershortageload where  CustomerCode='" + TxtACustomerCode.Text + "' AND ShortageQty>0", "GRN", "GrnNo", "GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "MaterialCode", "Material Code", "ReceivedQty", "Received Qty", "DcNo", "Bill No", "DcDate", "Bill Date", "", "", "", 0, "");
                        
                        }
                    }
                    else
                    {
                        //if (CmpPartyType.Text == "Supplier")
                        //{
                        //    SW.SWComSearch("SELECT GrnNo,GrnDate,MaterialCode,PndQty,ReceivedQty,Uom,DcNo,DcDate,stockqty from viewsuppliershortageload where PartyType='" + CmpPartyType.Text + "'and SupplierCode='" + TxtACustomerCode.Text + "'", "GRN", "GrnNo", "GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "ItemCode", "Material Code", "ReceivedQty", "Received Qty", "Uom", "Uom", "DcNo", "DcNo", "DcDate", "Dc Date", "", 0, "");
                        //}
                        //else if (CmpPartyType.Text == "Subcontractor")
                        //{
                        //    SW.SWComSearch("select * from viewgrnshortageload where PartyType='" + CmpPartyType.Text + "'and SubContCode='" + TxtACustomerCode.Text + "'", "GRN", "SCGrnNo", "SCGrnDate", this, "where", "Grn No", "Grn Date", "Desc", "ItemCode", "Material Code", "RecQuantity", "Received Qty", "Uom", "Uom", "SCDcNo", "DcNo", "SCDcDate", "Dc Date", "", 0, "");
                        //}
                        //else if (CmpPartyType.Text == "Customer")
                        //{
                        //    SW.SWComSearch("select GrnNo,GrnDate,MaterialCode,ReceivedQty,Uom,DcNo,DcDate,stockqty from viewcustomershortageload where CustomerCode='" + TxtACustomerCode.Text + "'", "GRN", "a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "b.ItemCode", "Material Code", "b.ReceivedQty", "Received Qty", "b.Uom", "Uom", "a.DcNo", "DcNo", "a.DcDate", "Dc Date", "", 0, "");
                        //}
                        if (CmpPartyType.Text == "Supplier")
                        {
                            SW.SWComSearch("SELECT GrnNo,GrnDate,MaterialCode,PndQty,DcNo,DcDate,stockqty from viewsuppliershortageload where PartyType='" + CmpPartyType.Text + "'and SupplierCode='" + TxtACustomerCode.Text + "'", "GRN", "GrnNo", "GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "MaterialCode", "Material Code", "PndQty", "Pending Qty", "DcNo", "Bill No", "DcDate", "Bill Date", "", "", "", 0, "");
                        }
                        else if (CmpPartyType.Text == "Subcontractor")
                        {
                            //  SW.SWComSearch("select * from viewgrnshortageload where PartyType='" + CmpPartyType.Text + "'and SubContCode='" + TxtACustomerCode.Text + "'  AND ShortageQty>0", "GRN", "SCGrnNo", "SCGrnDate", this, "where", "Grn No", "Grn Date", "Desc", "ItemCode", "Material Code", "RecQuantity", "Received Qty", "Uom", "Uom", "SCDcNo", "DcNo", "SCDcDate", "Dc Date", "", 0, "");
                            SW.SWComSearch("SELECT SCGrnNo,SCGrnDate,MaterialCode,RecQuantity,SCDcNo,SCDcDate,stockqty from viewgrnshortageload where PartyType='" + CmpPartyType.Text + "'and SubContCode='" + TxtACustomerCode.Text + "' ", "GRN", "SCGrnNo", "SCGrnDate", this, "where", "Grn No", "Grn Date", "Desc", "MaterialCode", "Material Code", "RecQuantity", "Received Qty", "SCDcNo", "Bill No", "SCDcDate", "Bill Date", "", "", "", 0, "");
                        }
                        else if (CmpPartyType.Text == "Customer")
                        {
                            //SW.SWComSearch("select GrnNo,GrnDate,MaterialCode,ReceivedQty,Uom,DcNo,DcDate,stockqty from viewcustomershortageload where CustomerCode='" + TxtACustomerCode.Text + "'  AND ShortageQty>0", "GRN", "a.GrnNo", "a.GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "b.ItemCode", "Material Code", "b.ReceivedQty", "Received Qty", "b.Uom", "Uom", "a.DcNo", "DcNo", "a.DcDate", "Dc Date", "", 0, "");
                            SW.SWComSearch("SELECT GrnNo,GrnDate,MaterialCode,ReceivedQty,DcNo,DcDate,stockqty from viewcustomershortageload where  CustomerCode='" + TxtACustomerCode.Text + "'", "GRN", "GrnNo", "GrnDate", this, "where", "Grn No", "Grn Date", "Desc", "MaterialCode", "Material Code", "ReceivedQty", "Received Qty", "DcNo", "Bill No", "DcDate", "Bill Date", "", "", "", 0, "");

                        }
                    }
                    break;

                case "EditEntry":
                    SW.SWComSearch(" Select distinct EntryNo,EntryDate from Tbl_MatdisAdviceHd where  EntryDate between convert(datetime, '" + (txtFrom.Text) + "',103) and convert(datetime,'" + (txtTo.Text) + "',103)", "EditEntry", "EntryNo", "EntryDate", this, "where", "EntryNo", "EntryDate", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;

                case "ApprovedBy":
                    SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    break;
            }
        }

        public void ShowRecords(SWOT_MFG.FrmView Frm)
        {
            int selectedRow = FlexGrdAAPQP.Row;
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Location":
                    TxtALocationCode.Text = FrmView.listvar;
                    TxtALocationName.Text = FrmView.ListSubVar;
                    break;

                case "PartType":
                    TxtACustomerCode.Text = FrmView.listvar;
                    TxtACustomerName.Text = FrmView.ListSubVar;
                    break;

                case "EditEntry":
                    TxtAPQP.Text = FrmView.listvar;
                    break;

                case "ApprovedBy":
                    TxtApprovedBy.Text = FrmView.ListSubVar;
                    break;

                case "GRN":
                    FlexGrdAAPQP[selectedRow, 2] = FrmView.listvar;
                    FlexGrdAAPQP[selectedRow, 3] = FrmView.ListSubVar;
                    FlexGrdAAPQP[selectedRow, 6] = FrmView.ListSubVar1;
                    FlexGrdAAPQP[selectedRow, 7] = SW.SWGet_Name("ItemName","Tbl_ItemHd","ItemCode",FrmView.ListSubVar1);
                    FlexGrdAAPQP[selectedRow, 8] = FrmView.ListSubVar2;
                   // FlexGrdAAPQP[selectedRow, 9] = FrmView.ListSubVar3;
                    FlexGrdAAPQP[selectedRow, 15] = FrmView.ListSubVar3;
                    FlexGrdAAPQP[selectedRow, 16] = FrmView.ListSubVar4;

                  //  FlexGrdAAPQP[selectedRow, 16] = SW.SWGet_NameTwo("DcDate", "viewsuppliershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                    //FlexGrdAAPQP[selectedRow, 10] = FrmView.ListSubVar2;
                    FlexGrdAAPQP[selectedRow, 14] = SW.SWGet_Name("Uom","Tbl_ItemHd","ItemCode",FrmView.ListSubVar1);// FrmView.ListSubVar4;
                    if (CmpPartyType.Text == "Supplier")
                    {
                        FlexGrdAAPQP[selectedRow, 11] = SW.SWGet_NameTwo("ShortageQty", "viewsuppliershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                        FlexGrdAAPQP[selectedRow, 10] = SW.SWGet_NameTwo("stockqty", "viewsuppliershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                        FlexGrdAAPQP[selectedRow, 9] = SW.SWGet_NameTwo("ReceivedQty", "viewsuppliershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                    }
                    else if (CmpPartyType.Text == "Subcontractor")
                    {
                        FlexGrdAAPQP[selectedRow, 11] = SW.SWGet_NameTwo("ShortageQty", "viewgrnshortageload", "SCGrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                        String ScDcNo="";
                        ScDcNo = SW.SWGet_Name("DcNo", "Tbl_SCGrnDc", "SCGrnNo", FrmView.listvar);
                        FlexGrdAAPQP[selectedRow, 10] = SW.SWGet_NameTwo("stockqty", "viewgrnshortageload", "SCGrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                        FlexGrdAAPQP[selectedRow, 9] = SW.SWGet_NameTwo("RecQuantity", "viewgrnshortageload", "SCGrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
 
                    }
                    else if (CmpPartyType.Text == "Customer")
                    {
                        FlexGrdAAPQP[selectedRow, 11] = SW.SWGet_NameTwo("ShortageQty", "viewcustomershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                        FlexGrdAAPQP[selectedRow, 10] = SW.SWGet_NameTwo("stockqty", "viewcustomershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
                        FlexGrdAAPQP[selectedRow, 9] = SW.SWGet_NameTwo("ReceivedQty", "viewcustomershortageload", "GrnNo", FrmView.listvar, "MaterialCode", FrmView.ListSubVar1);
 
                    }
                   break;

                //case "Responsibilities":
                //    FlexGrdAAPQP[selectedRow, 6] = FrmView.listvar;
                //    break;

            }
        }

        public void ChangeRecord(String StrAction)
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

        private void InsertTable(String FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();

            string com = TxtAEntryNo.Text + "/" + TxtAAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("GrnNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Grndate", typeof(string)));
            DtData.Columns.Add(new DataColumn("LotNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("GroupCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("RecQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ChallanQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("ShortageQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("StockQty", typeof(string)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ItemName", typeof(string)));
            DtData.Columns.Add(new DataColumn("DcNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Dcdate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["GrnNo"] = Convert.ToString(FlexGrdAAPQP[i + 1, 2]);
                DRow["Grndate"] = Convert.ToString(FlexGrdAAPQP[i + 1, 3]);
                DRow["LotNo"] = Convert.ToString(FlexGrdAAPQP[i + 1, 4]);
                DRow["GroupCode"] = Convert.ToString(FlexGrdAAPQP[i + 1, 5]);
                DRow["ItemCode"] = Convert.ToString(FlexGrdAAPQP[i + 1, 6]);
                DRow["ItemName"] = Convert.ToString(FlexGrdAAPQP[i + 1, 7]);
                DRow["ChallanQty"] = Convert.ToString(FlexGrdAAPQP[i + 1, 8]);
                DRow["RecQty"] = Convert.ToString(FlexGrdAAPQP[i + 1, 9]);
                DRow["StockQty"] = Convert.ToString(FlexGrdAAPQP[i + 1, 10]);
                 DRow["ShortageQty"] = Convert.ToString(FlexGrdAAPQP[i + 1, 11]);
                 DRow["UOM"] = Convert.ToString(FlexGrdAAPQP[i + 1, 14]);
                DRow["DcNo"] = Convert.ToString(FlexGrdAAPQP[i + 1, 15]);
                DRow["Dcdate"] = Convert.ToString(FlexGrdAAPQP[i + 1, 16]);
                 DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            String IncNo1;

            IncNo1 = TxtAEntryNo.Text.Substring(0, 5);

            DtInsert = BL.InsertNPDAPQP(com.ToString(), TxtAEntryDate.Text,TxtALocationCode.Text, TxtAAccYear.Text, IncNo1, TxtACustomerCode.Text, TxtACustomerName.Text,
            TxtSupDcNo.Text, TxtSupDcDate.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, TxtPrepared.Text, TxtApprovedBy.Text, CmpPartyType.Text, CmpIssueType.Text, DtAllocate, TxtRemarks.Text);

            StrErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (StrErrorResult == "No Error" || StrErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                DtData.Rows.Clear();
                FlexGrdAAPQP.Rows.Count = 1;
                FlexGrdAAPQP.Rows.Count = 2;
                SW.SWCntrlsClear(this);
                //SW.SetFunctionalrights("Marketing", "Delivery Challan");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                FillGrid();
                //SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
                //TxtToDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                CodeGen();
                //FlexGrdAAPQP.Rows.Count = 2;
                TxtPrepared.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }



        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SWCntrlsClear(this);
                FillGrid();
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
            finally
            {
                //TheReader.Close();
                //con.Close();
                //TxtSEmployeeCode.Focus();
            }
        }


        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
           // FGrdEAPQP.Rows.Count = 1;

            sShow();
            Filldt = BL.selectNPDAPQP(MdlAuto.StrAccYear,"","", "FillGridNew");


            if (Filldt.Rows.Count > 0)
            {
                FGrdEAPQP.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FGrdEAPQP);
            }
            else
            {
                FGrdEAPQP.DataSource = Filldt;
                FGrdEAPQP.Refresh();
            }
               /* for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdEAPQP.Rows.Add();
                    //FGrdEAPQP[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["EntryNo"].ToString();
                    FGrdEAPQP[i + 1, 2] = Filldt.Rows[i]["EntryDate"].ToString();
                    FGrdEAPQP[i + 1, 3] = Filldt.Rows[i]["GrnNo"].ToString();
                    FGrdEAPQP[i + 1, 4] = Convert.ToDateTime(Filldt.Rows[i]["Grndate"]).ToString("dd/MM/yyyy");
                    FGrdEAPQP[i + 1, 5] = Filldt.Rows[i]["ItemCode"].ToString();
                    FGrdEAPQP[i + 1, 6] = Filldt.Rows[i]["ItemName"].ToString();
                    //FGrdEAPQP[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_MatdisAdviceHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    //FlexGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    //FlexGrdEAPQP[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }
                SW.SWRowHeaderNoComp(FGrdEAPQP);*/
            
        }



        private void FillGrid1()
        {
            DataTable Filldt = new DataTable();
            sShow();
            Filldt = BL.selectNPDAPQP(MdlAuto.StrAccYear, "", "", "ShowAll");


            if (Filldt.Rows.Count > 0)
            {
                FGrdEAPQP.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FGrdEAPQP);
            }
            else
            {
                FGrdEAPQP.DataSource = Filldt;
                FGrdEAPQP.Refresh();
            }
        }

        private void TxtAAccYear_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAAccYear_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtAEntryDate_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtAEntryDate_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtALocationName_KeyDown(object sender, KeyEventArgs e)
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

        private void TxtALocationName_KeyPress(object sender, KeyPressEventArgs e)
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

        private void TxtALocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmAPQP");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_Enter(object sender, EventArgs e)
        {
            try
            {
                SW.VisibleF1Hlp(label41, LblDate, 0);
                LblDate.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEntryDate_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtAEntryDate.Text != "")
                {
                    if (TxtAEntryDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtAEntryDate.Text);
                        TxtAEntryDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        private void GrdType_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdEAPQP.Row;
                if (FGrdEAPQP.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdEAPQP[selectedRow, 1]) != "")
                        {
                            if (FGrdEAPQP.ColSel == 8)
                            {
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = sps[0];
                                TxtAAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                TbCtrlAPQP.SelectedTab = Add;
                                //TxtAPartNo.Focus();
                                SW.SWFormButtonStatus(this, "Update");
                                TxtPrepared.Text = MdlAuto.StrUserName;
                            }
                            else if (FGrdEAPQP.ColSel == 6)
                            {
                                StrAction = "Delete";
                                string APQPNo = Convert.ToString(FGrdEAPQP[selectedRow, 1]);
                                string TblAPQPNo = SW.SWGet_Name("APQPNo", "Tbl_MatdisAdviceHd", "APQPNo", APQPNo);
                                if (APQPNo == TblAPQPNo)
                                {
                                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(FlexGrdEAPQP[selectedRow, 1]), "", "", "Invoice"))
                                    // {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        DataTable DeleteDtData = new DataTable();
                                        string sp = (Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                        string[] sps;
                                        sps = sp.Split("/".ToCharArray());
                                        TxtAEntryNo.Text = sps[0];
                                        TxtAAccYear.Text = sps[1];
                                        DisplayHeaderTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                        DisplayDtTable(Convert.ToString(FGrdEAPQP[selectedRow, 1]));
                                        ChangeRecord(StrAction);
                                        ClearControl();
                                        FillGrid();
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();
                                        TxtPrepared.Text = MdlAuto.StrUserName;
                                    }
                                    //}
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid();
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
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

        public void DisplayDtTable(string EntryNo)
        {

            DataTable DT = new DataTable();
            FlexGrdAAPQP.Rows.Count = 1;
            DT = BL.selectNPDAPQP(EntryNo,"","", "SelectDt");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGrdAAPQP.Rows.Add();
                FlexGrdAAPQP[i + 1, 2] = DT.Rows[i]["GrnNo"].ToString();
                FlexGrdAAPQP[i + 1, 3] = DT.Rows[i]["Grndate"].ToString();
                FlexGrdAAPQP[i + 1, 4] = DT.Rows[i]["LotNo"].ToString();
                FlexGrdAAPQP[i + 1, 5] = DT.Rows[i]["GroupCode"].ToString();
                FlexGrdAAPQP[i + 1, 6] = DT.Rows[i]["ItemCode"].ToString();
                FlexGrdAAPQP[i + 1, 7] = DT.Rows[i]["ItemName"].ToString();
                FlexGrdAAPQP[i + 1, 9] = DT.Rows[i]["RecQty"].ToString();
                FlexGrdAAPQP[i + 1, 8] = DT.Rows[i]["ChallanQty"].ToString();
                FlexGrdAAPQP[i + 1, 10] = DT.Rows[i]["StockQty"].ToString();

                FlexGrdAAPQP[i + 1, 11] = DT.Rows[i]["ShortageQty"].ToString();
                FlexGrdAAPQP[i + 1, 14] = DT.Rows[i]["UOM"].ToString();
                FlexGrdAAPQP[i + 1, 15] = DT.Rows[i]["DcNo"].ToString();
                FlexGrdAAPQP[i + 1, 16] = DT.Rows[i]["Dcdate"].ToString();
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
            }


        }

        public void DisplayHeaderTable(String EntryNo)
        {
            try
            {
                DataTable DS = new DataTable();
                DS = BL.selectNPDAPQP(EntryNo, "", "","SelectHd");
                if (DS.Rows.Count > 0)
                {
                    //TxtAEntryNo.Text = DS.Rows[0]["APQPNo"].ToString();
                    TxtAAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                    if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                    {
                        TxtAEntryDate.Text = "";
                    }
                    else
                    {
                        TxtAEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtACustomerCode.Text = DS.Rows[0]["SupplierCode"].ToString();
                    TxtRemarks.Text = DS.Rows[0]["Remarks"].ToString();
                    TxtACustomerName.Text = DS.Rows[0]["SupplierName"].ToString();
                    CmpPartyType.Text = DS.Rows[0]["PartyType"].ToString();
                    TxtSupDcNo.Text = DS.Rows[0]["SupDcNo"].ToString();
                    TxtALocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                    TxtALocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());
                    if (Convert.ToString(DS.Rows[0]["SupDcDate"]) == "")
                    {
                        TxtSupDcDate.Text = "";
                    }
                    else
                    {
                        TxtSupDcDate.Text = (Convert.ToDateTime(DS.Rows[0]["SupDcDate"]).ToString("dd/MM/yyyy"));
                    }
                    CmpIssueType.Text = DS.Rows[0]["IssueType"].ToString();
                    TxtPrepared.Text = DS.Rows[0]["PreparedBy"].ToString();
                    TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void ClearControl()
        {
            TxtALocationCode.Clear();
            TxtALocationName.Clear();
            TxtAEntryNo.Clear();
            TxtAEntryDate.Clear();
            
            TxtACustomerCode.Clear();
            TxtACustomerName.Clear();
            TxtAAccYear.Clear();
            
        }

        private void sShow()
        {
            //if (TxtELocation.Text == "")
            //{
            //    TxtELocation.ForeColor = Color.Gray;
            //    TxtELocation.Text = "Press F1 For Choose";
            //    this.TxtELocation.Leave += new System.EventHandler(this.TxtELocation_Leave);
            //    this.TxtELocation.Enter += new System.EventHandler(this.TxtELocation_Enter);
            //}
            //if (TxtEPartNo.Text == "")
            //{
            //    TxtEPartNo.ForeColor = Color.Gray;
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    this.TxtEPartNo.Leave += new System.EventHandler(this.TxtEPartNo_Leave);
            //    this.TxtEPartNo.Enter += new System.EventHandler(this.TxtEPartNo_Enter);
            //}
            //if (TxtECustomerCode.Text == "")
            //{
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    this.TxtECustomerCode.Leave += new System.EventHandler(this.TxtECustomerCode_Leave);
            //    this.TxtECustomerCode.Enter += new System.EventHandler(this.TxtECustomerCode_Enter);
            //}
        }

        private void FrmAPQP_Activated(object sender, EventArgs e)
        {

            String Temp = "";
            //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "PurchaseIndent", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp == "")
            {
                MdlAuto.StrUpate = "1";
            }
            else
            {
                MdlAuto.StrUpate = "1";
            }
            String Temp1 = "";
            //Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "PurchaseIndent", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
            if (Temp1 == "")
            {
                MdlAuto.StrDelete = "1";
            }
            else
            {
                MdlAuto.StrDelete = "1";
            }

        }

        private void FrmAPQP_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("APQP", "APQP");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");
        }

        private void FrmAPQP_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);
        }


        private void TxtELocation_Leave(object sender, EventArgs e)
        {
            //if (TxtELocation.Text.Length == 0)
            //{
            //    TxtELocation.Text = "Press F1 For Choose";
            //    TxtELocation.ForeColor = Color.Gray;
            //}

        }

        private void TxtELocation_Enter(object sender, EventArgs e)
        {
            //if (TxtELocation.Text.Length == 0)
            //{
            //    TxtELocation.Text = "Press F1 For Choose";
            //    TxtELocation.ForeColor = Color.Gray;
            //}

        }

        private void TxtEPartNo_Leave(object sender, EventArgs e)
        {
            //if (TxtEPartNo.Text.Length == 0)
            //{
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    TxtEPartNo.ForeColor = Color.Gray;
            //}

        }

        private void TxtEPartNo_Enter(object sender, EventArgs e)
        {
            //if (TxtEPartNo.Text.Length == 0)
            //{
            //    TxtEPartNo.Text = "Press F1 For Choose";
            //    TxtEPartNo.ForeColor = Color.Gray;
            //}

        }

        private void TxtECustomerCode_Enter(object sender, EventArgs e)
        {
            //if (TxtECustomerCode.Text.Length == 0)
            //{
            //    TxtECustomerCode.Text = "Press F1 For Choose";
            //    TxtECustomerCode.ForeColor = Color.Gray;
            //}
        }

        private void TxtECustomerCode_Leave(object sender, EventArgs e)
        {
        //    if (TxtECustomerCode.Text.Length == 0)
        //    {
        //        TxtECustomerCode.Text = "Press F1 For Choose";
        //        TxtECustomerCode.ForeColor = Color.Gray;
        //    }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            SFill("Process");
            ClearControl();
            sShow();
        }

        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();
            // FGrdEAPQP.Rows.Count = 1;

            Filldt = BL.selectNPDAPQP(TxtAPQP.Text, txtFrom.Text, txtTo.Text, "Get");
            if (Filldt.Rows.Count > 0)
            {
                FGrdEAPQP.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FGrdEAPQP);
            }
            else
            {
                FGrdEAPQP.DataSource = Filldt;
                FGrdEAPQP.Refresh();
            }


            /* for (int i = 0; i < Filldt.Rows.Count; i++)
             {
                 FGrdEAPQP.Rows.Add();
                 //FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                 FGrdEAPQP[i + 1, 1] = Filldt.Rows[i]["EntryNo"].ToString();
                 FGrdEAPQP[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                 FGrdEAPQP[i + 1, 3] = Filldt.Rows[i]["SupplierCode"].ToString();
                 FGrdEAPQP[i + 1, 4] = Filldt.Rows[i]["SupplierName"].ToString();
                 FGrdEAPQP[i + 1, 5] = Filldt.Rows[i]["SupDcNo"].ToString();
                 FGrdEAPQP[i + 1, 6] = Filldt.Rows[i]["SupDcDate"].ToString();
                 
             }
             SW.SWRowHeaderNocomp(FGrdEAPQP);*/


        }

        private void DTPFromDt_ValueChanged(object sender, EventArgs e)
        {
            //if (DTPFromDt.Text != "")
            //{
            //    TxtFromDt.Text = Convert.ToDateTime(DTPFromDt.Text).ToString("dd/MM/yyyy");
            //}
        }

        private void DTPToDt_ValueChanged(object sender, EventArgs e)
        {
            ////if (DTPToDt.Text != "")
            ////{
            ////    TxtToDt.Text = Convert.ToDateTime(DTPToDt.Text).ToString("dd/MM/yyyy");
            ////}
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            //sShow();
            //SFill("Show");
            //SW.AccyearValidation(TxtFromDt, TxtToDt, DTPFromDt, DTPToDt);
            //DTPFromDt.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));

        }

        private void button1_Click(object sender, EventArgs e)
        {
            ClearControl();
        }
        

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtELocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Location1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Customer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TbCtrlAPQP_Click(object sender, EventArgs e)
        {

        }

        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TbCtrlAPQP.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FGrdEAPQP.Rows.Count) > 1)
                {
                    sShow();
                    FillGrid();
                    txtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                    txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtPrepared.Text = MdlAuto.StrUserName;
                    FlexGrdAAPQP.Rows.Count = 2;
                }

                          }
            else
            {

                if (StrAction == "Cancel")
                {
                    int Currentrow = FlexGrdAAPQP.Row;

                    //StrAction = "Save";
                    // BtnSubmit.Text = "&Submit";

                    // txtPrepare.Text = MdlAuto.StrUserName;

                    if (BtnSubmit.Text == "&Submit")
                    {
                        //textreadonly(TxtALocationCode, TxtAPartNo, "add");
                    }
                    FlexGrdAAPQP.Rows.Count = 2;
                }
            }

        }
        private void textreadonly(TextBox textvalue1, TextBox textvalue2, string auto)
        {
            if (auto == "update")
            {
                if (textvalue1.Text != "" && textvalue2.Text != "")
                {
                    textvalue1.Enabled = false;
                    textvalue1.BackColor = Color.LightGray;
                    textvalue2.Enabled = false;
                    textvalue2.BackColor = Color.LightGray;
                    Font font = new Font("Microsoft Sans Serif", 9.0f, FontStyle.Bold);
                    textvalue1.Font = font;
                    textvalue2.Font = font;
                }
            }
            else
            {
                textvalue1.Enabled = true;
                textvalue1.BackColor = Color.White;
                textvalue2.Enabled = true;
                textvalue2.BackColor = Color.White;
                Font font = new Font("Microsoft Sans Serif", 9.0f);
                textvalue1.Font = font;
                textvalue2.Font = font;

            }

        }

        private void TxtALocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtALocationCode_Enter(object sender, EventArgs e)
        {
            ////if (TxtALocationCode.Text.Length == 0)
            ////{
            ////    TxtALocationCode.Text = "Press F1 For Choose";
            ////    TxtALocationCode.ForeColor = Color.Gray;
            ////}

        }

        private void TxtALocationCode_Leave(object sender, EventArgs e)
        {
            //if (TxtALocationCode.Text.Length == 0)
            //{
            //    TxtALocationCode.Text = "Press F1 For Choose";
            //    TxtALocationCode.ForeColor = Color.Gray;
            //}

        }

        private void TxtAPartNo_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = false;
        }

        private void TxtAPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part1");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TxtAPartNo_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(label2, LblHelp, 0);
            label2.Visible = true;
        }

        private void TxtACustomerCode_Enter(object sender, EventArgs e)
        {
            SW.VisibleF1Hlp(TxtACustomerCode, label4, 0);
            label4.Visible = true;
        }

        private void TxtACustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //    FrmV.ShowDialog(this);
            //    e.Handled = true;
            //}
        }

        private void TxtACustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("PartType");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtACustomerCode_Leave(object sender, EventArgs e)
        {
            LblHelp.Visible = true;
        }

        private void TxtALocationCode_TextChanged(object sender, EventArgs e)
        {

        }

        private void FrmAPQP_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWFormColor(this);
                TxtALocationCode.Focus();
                CodeGen();
                SW.SWRowHeaderNocomp(FlexGrdAAPQP);
                SW.SWRowHeaderNocomp(FGrdEAPQP);
                //SW.SetFunctionalrights("NPD", "APQP");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                // FillGrid();
                TxtALocationCode.Focus();
                txtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPartNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtALocationCode_MouseDoubleClick(object sender, MouseEventArgs e)
        {
        //    Callsearch("Location");
        //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
        //    FrmV.ShowDialog(this);
        }

        private void fBtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    //SW.SetFunctionalrights("NPD", "APQP");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdAAPQP.Rows.Count = 1;
                    //FlexGrdAAPQP.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtALocationCode, TxtALocationName);
                    CodeGen();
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

        private void FlexGrdAAPQP_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdAAPQP.Row;

            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if (e.KeyCode == Keys.F1)
            {
                if (FlexGrdAAPQP.ColSel == 2)
                {
                   
                     
                        //FlexGrdAAPQP.AllowEditing = false;
                        Callsearch("GRN");
                        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);
                    
                    //else
                    //{
                    //    FlexGrdAAPQP.AllowEditing = true;
                    //}
                }

                
            }
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdAAPQP, FlexGrdAAPQP.Cols.Count, 13);
            }
           
            if (e.KeyCode == Keys.F2)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    SW.C1RowDelete(FlexGrdAAPQP);
                }
            }

            if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdAAPQP);

            }
            SW.SWRowHeaderNocomp(FlexGrdAAPQP);
        }

        private void FlexGrdAAPQP_DoubleClick(object sender, EventArgs e)
        {
            int selectedRow = FlexGrdAAPQP.Row;
            //////int CurrentRow = FlexGrdAAPQP.Row;

            if (FlexGrdAAPQP.ColSel == 2)
            {
                    //FlexGrdAAPQP.AllowEditing = false;
                Callsearch("GRN");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);
                }
            ////    //else
            ////    //{
            ////    //    FlexGrdAAPQP.AllowEditing = true;
            ////    //}
            ////}

           

            ////else if (FlexGrdAAPQP.ColSel == 6)
            ////{

            ////    Callsearch("Responsibilities");
            ////        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            ////        FrmV.Show(this);
                

            ////}
            //    if (FlexGrdAAPQP.ColSel == 2)
            //    {
            //        {
            //            Callsearch("Activity");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else if (FlexGrdAAPQP.ColSel == 9)
            //    {
            //        {
            //            Callsearch("Responsibility");
            //            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
            //            FrmV.ShowDialog(this);
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show("Please Select Activity and Responsibility");
            //    }
        }
        private void stringcheck()
        {
            //for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            //{
            //    if (FlexGrdAAPQP[i, 4].ToString() == "" || FlexGrdAAPQP[i, 4].ToString() == null)
            //    {
            //        FlexGrdAAPQP[i, 4] = "";
            //    }
            //}
        }

        private void FlexGrdAAPQP_LeaveCell(object sender, EventArgs e)
        
        {
            try
            {
                int selectedRow = FlexGrdAAPQP.Row;
                double AdvQty = 0.0, RecQty = 0.0, ChellanQty = 0.0;
                if (FlexGrdAAPQP.ColSel == 11)
                {

                    for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
                    {
                        ChellanQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 10]);
                        AdvQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 11]);

                        if (AdvQty > ChellanQty)
                        {
                            MessageBox.Show("Available Qty -->" + ChellanQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            FlexGrdAAPQP[i + 1, 11] = "0.0";
                        }
                    }
                }
            }
            
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        
        }
        
        private void FlexGrdAAPQP_Click(object sender, EventArgs e)
        {
            //int selectedRow = FlexGrdAAPQP.Row;
            //if (FlexGrdAAPQP.ColSel == 3)
            //{
            //    if (Convert.ToString(FlexGrdAAPQP[selectedRow, 2]) != "")
            //    {
            //        (FlexGrdAAPQP[selectedRow, 9]) = "Pending";
            //    }
            //}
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
                    //if (SW.ChkReverseData("This DC No", "Tbl_InvoiceDt1", "DCNo", Convert.ToString(TxtLocationCode.Text + TxtDcNo.Text + '/' + TxtAccYear.Text), "", "", "Invoice"))
                    //{
                    //    StrAction = "Update";
                    //}
                    //else
                    //{
                    //    return;
                    //}
                }
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdAAPQP))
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

        private void TbCtrlAPQP_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlAPQP.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    //FlxGrdMeasureSysAnalysis.Rows.Count = 1;

                    CodeGen();
                    StrAction = "Save";
                    FillGrid();
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    txtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                    txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    TxtPrepared.Text = MdlAuto.StrUserName;
                    FlexGrdAAPQP.Rows.Count = 1;
                    FlexGrdAAPQP.Rows.Count = 2;
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        //  FlxGrdMeasureSysAnalysis.Rows.Count = 1;
                        CodeGen();
                        ///AutoGen();
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        txtFrom.Text = ("01/04/" + MdlAuto.StrAccYear.Substring(0, 4));
                        txtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        FlexGrdAAPQP.Rows.Count = 1;
                        FlexGrdAAPQP.Rows.Count = 2;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdEAPQP);
        }

        private void TxtAPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtACustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PartType");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location1");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FGrdEAPQP_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FGrdEAPQP.MouseRow > 0)
                {
                    int CurrentRow = FGrdEAPQP.Row;
                    if (CurrentRow >= 1)
                    {
                        if (Convert.ToString(FGrdEAPQP[CurrentRow, 1]) != "" || Convert.ToString(FGrdEAPQP[CurrentRow, 1]) != null)
                        {
                            if (FGrdEAPQP.ColSel == 7)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Schedule");
                                //  MonthlySchedule_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = Convert.ToString(FGrdEAPQP[CurrentRow, 1]);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtAEntryNo.Text = Convert.ToString(FGrdEAPQP[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                                //TxtSchAcc.Text = sps[1];
                                DisplayHeaderTable(sp);
                                DisplayDtTable(sp);

                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");

                                FGrdEAPQP.Col = 1;
                            }
                            else if (FGrdEAPQP.ColSel == 8)
                            {

                                StrAction = "Delete";
                                FGrdEAPQP.Col = 1;
                                string SchNo = Convert.ToString(FGrdEAPQP[CurrentRow, 1]);
                                //string TblSchNo = SW.SWGet_Name("MonthSchNo", "Tbl_SchMonthHd", "MonthSchNo", SchNo);
                                //if (SchNo == TblSchNo)
                                //{
                                if (SW.ChkReverseData("This Schedule No", "Tbl_SchAmdHd", "MonthSchNo", Convert.ToString(FGrdEAPQP[CurrentRow, 1]), "", "", "Schedule Amendment"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDAPQP(Convert.ToString(FGrdEAPQP[CurrentRow, 1]), "","", "Delete");

                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                       
                                            MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                            //FGrdEAPQP.Rows.Count = 1;
                                            //FGrdEAPQP.Rows.Count = 2;
                                            SW.SWCntrlsClear(this);
                                            StrAction = "Save";
                                            SW.SWFormButtonStatus(this, "Save");
                                             FillGrid();
                                             //int Row = FGrdEAPQP.Row;
                                            //SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                                            //DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


                                        
                                    }

                                    //}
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

        private void TxtALocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnShow_Click_1(object sender, EventArgs e)
        {
            FillGrid1();
        }

        private void BtnGet_Click_1(object sender, EventArgs e)
        {
            SFill("");
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Customer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPQP_DoubleClick(object sender, EventArgs e)
        {

            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("EditEntry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAPQP_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditEntry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            TxtAPQP.Clear();
            txtFrom.Clear();
            txtTo.Clear();
            //TxtEPartName.Clear();
            //TxtECustomerCode.Clear();
            //TxtECustomerName.Clear();
            //TxtFromDt.Clear();
            //TxtToDt.Clear();
            //TxtAPQP.Clear();
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            TxtSupDcDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void FlexGrdAAPQP_EnterCell(object sender, EventArgs e)
        {
            for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            {
               Double challanqty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 8]);
               Double RecQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 9]);


               if (challanqty != 0.00 && RecQty != 0.00)
               {
                   FlexGrdAAPQP[i + 1, 11] = Convert.ToDouble(challanqty - RecQty);
               }

                //if (RecQty > AdvQty)
                //{
                //    MessageBox.Show("Available Qty -->" + AdvQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                //    FlexGrdAAPQP[i + 1, 9] = "0.0";
                //}
            }




            //try
            //{
            //    int selectedRow = FlexGrdAAPQP.Row;
            //    double AdvQty = 0.0, RecQty = 0.0;
            //    if (FlexGrdAAPQP.ColSel == 8 || FlexGrdAAPQP.ColSel == 9 || FlexGrdAAPQP.ColSel == 10)
            //    {
            //        for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
            //        {
            //            AdvQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 10]);
            //            RecQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 9]);

            //           FlexGrdAAPQP[i + 1, 10] = Convert.ToDouble(AdvQty - RecQty);

            //            if (RecQty > AdvQty)
            //            {
            //                MessageBox.Show("Available Qty -->" + AdvQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            //                FlexGrdAAPQP[i + 1, 9] = "0.0";
            //            }
            //        }
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void FlexGrdAAPQP_Validated(object sender, EventArgs e)
        {

        }

        private void FlexGrdAAPQP_Validating(object sender, CancelEventArgs e)
        {
        }

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            txtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {
            txtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
        }

        private void txtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (StrAction == "New" | StrAction == "ADD" | StrAction == "Edit" | StrAction == "UPDATE" | StrAction == "DELETE")
                //{
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtFrom);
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
            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }     
        }

        private void txtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (StrAction == "New" | StrAction == "ADD" | StrAction == "Edit" | StrAction == "UPDATE" | StrAction == "DELETE")
                //{
                int keyascii = 0;
                keyascii = Convert.ToInt32(e.KeyChar);
                if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
                {
                    if (SW.SWDateChar(keyascii) != 0)
                    {
                        e.Handled = true;
                        SW.SWDate(keyascii, txtTo);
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
            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }     
        }

        private void txtTo_KeyDown(object sender, KeyEventArgs e)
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

        private void txtTo_Leave(object sender, EventArgs e)
        {
            try
            {
                LblDate.Visible = false;
                if (TxtAEntryDate.Text != "")
                {
                    if (TxtAEntryDate.Text.Length < 10)
                    {
                        SW.IsDate(TxtAEntryDate.Text);
                        TxtAEntryDate.Clear();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprovedBy_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ApprovedBy");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "APQP");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtApprovedBy_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    //SW.SetFunctionalrights("NPD", "APQP");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdAAPQP.Rows.Count = 1;
                    //FlexGrdAAPQP.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtALocationCode, TxtALocationName);
                    CodeGen();
                    TxtPrepared.Text = MdlAuto.StrUserName;
                    FlexGrdAAPQP.Rows.Count = 2;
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

        private void FlexGrdAAPQP_Validated_1(object sender, EventArgs e)
        {
            try
            {
                int selectedRow = FlexGrdAAPQP.Row;
                double AdvQty = 0.0, RecQty = 0.0, ChellanQty = 0.0;
                if (FlexGrdAAPQP.ColSel == 11)
                {

                    for (int i = 0; i < FlexGrdAAPQP.Rows.Count - 1; i++)
                    {
                        ChellanQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 10]);
                        AdvQty = Convert.ToDouble(FlexGrdAAPQP[i + 1, 11]);

                        if (AdvQty > ChellanQty)
                        {
                            MessageBox.Show("Available Qty -->" + ChellanQty, SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                            FlexGrdAAPQP[i + 1, 11] = "0.0";
                        }
                    }
                }
            }
            //}
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
           
        }

        private void TxtSupDcDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtSupDcDate);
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CmpPartyType_SelectedIndexChanged(object sender, EventArgs e)
        {
            TxtACustomerCode.Clear();
            TxtACustomerName.Clear();
            TxtSupDcNo.Clear();
            TxtSupDcDate.Clear();
            FlexGrdAAPQP.Rows.Count = 1;
            FlexGrdAAPQP.Rows.Count = 2;
        }


    }

}

