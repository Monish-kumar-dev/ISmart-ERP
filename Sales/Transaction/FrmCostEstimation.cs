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
    public partial class FrmCostEstimation : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        int _intInc_No;
        DataTable PageDt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData2 = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtData = new DataTable();

        DataTable DtAllocate = new DataTable();
        DataTable DtAllocate1 = new DataTable();
        DataTable DtAllocate2 = new DataTable();
        DataTable DtAllocate3 = new DataTable();

        DataRow DRow=null;
        DataRow DRow1=null;
        DataRow DRow2=null;
        DataRow DRow3=null;
      
        public FrmCostEstimation()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            int CurrentRow = GrdMaterial.Row;
            GrdMaterial[CurrentRow, 5] = "Click";
            GrdMaterial[CurrentRow, 7] = "Click";
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            filter();
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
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

        private void FrmCostEstimation_Load(object sender, EventArgs e)
        {
            try
            {
                SW.SWRowHeaderNocomp(GrdOperation);
                SW.SWRowHeaderNocomp(GrdMaterial);
                SW.SWRowHeaderNocomp(GrdMaterial);
                DTP1.Value = DateTime.Now;
                DTP2.Value = DateTime.Now;    
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CodeGen();
                FillGrid();
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4))); 
                digit();
                int CurrentRow = GrdMaterial.Row;
                GrdMaterial[CurrentRow, 5] = "Click";
                GrdMaterial[CurrentRow, 7] = "Click";

                DtData1.Columns.Add(new DataColumn("CostEstimationNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperationSeq", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Machine", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ToolingCost", typeof(string)));
                DtData1.Columns.Add(new DataColumn("NoofTools", typeof(string)));
                DtData1.Columns.Add(new DataColumn("OperationCost", typeof(string)));
                DtData1.Columns.Add(new DataColumn("Gauges", typeof(double)));
                DtData1.Columns.Add(new DataColumn("TotalCost", typeof(double)));
                DtData1.Columns.Add(new DataColumn("TotalToolCost", typeof(double)));
                DtData1.Columns.Add(new DataColumn("UserId", typeof(string)));
                DtData1.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));

                DtData2.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MaterialName", typeof(string)));
                DtData2.Columns.Add(new DataColumn("CostEstimationNo", typeof(string)));
                DtData2.Columns.Add(new DataColumn("MaterialSpecification", typeof(string)));
                DtData2.Columns.Add(new DataColumn("parameter1", typeof(string)));
                DtData2.Columns.Add(new DataColumn("parameter2", typeof(string)));
                DtData2.Columns.Add(new DataColumn("parameter3", typeof(string)));
                DtData2.Columns.Add(new DataColumn("uom1", typeof(string)));
                DtData2.Columns.Add(new DataColumn("uom2", typeof(string)));
                DtData2.Columns.Add(new DataColumn("uom3", typeof(string)));
                DtData2.Columns.Add(new DataColumn("specification1", typeof(double)));
                DtData2.Columns.Add(new DataColumn("specification2", typeof(double)));
                DtData2.Columns.Add(new DataColumn("specification3", typeof(double)));
                DtData2.Columns.Add(new DataColumn("UserId", typeof(string)));
                DtData2.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));
                DtData2.Columns.Add(new DataColumn("SINo", typeof(double)));

                DtData3.Columns.Add(new DataColumn("CostEstimationNo", typeof(string)));
                DtData3.Columns.Add(new DataColumn("BasicCost", typeof(string)));
                DtData3.Columns.Add(new DataColumn("EdPer", typeof(string)));
                DtData3.Columns.Add(new DataColumn("EdAmt", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CessPer", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CessAmt", typeof(string)));
                DtData3.Columns.Add(new DataColumn("CessPer1", typeof(string)));
                 DtData3.Columns.Add(new DataColumn("CessAmt1", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TaxType", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TaxPer", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TaxAmt", typeof(string)));
                 DtData3.Columns.Add(new DataColumn("SlitPer", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlitAmt", typeof(string)));
                DtData3.Columns.Add(new DataColumn("Other", typeof(string)));
                DtData3.Columns.Add(new DataColumn("TotRmCost", typeof(string)));
                DtData3.Columns.Add(new DataColumn("SlNo", typeof(int)));
                DtData3.Columns.Add(new DataColumn("RowNo", typeof(int)));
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
                _intInc_No = SW.SWGetMaxCode("Tbl_CostEstimationHd", "IncNo", "AccYear", "", SWOT_MFG.MdlAuto.StrAccYear, "");
                TxtEstimationDate.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
                TmpInc = Convert.ToString(String.Format("{0:D3}", _intInc_No));
                TxtEstimationNo.Text = "00" + TmpInc;
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            }
        }

        private void FrmCostEstimation_FormClosing(object sender, FormClosingEventArgs e)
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
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCostEstimation_KeyPress(object sender, KeyPressEventArgs e)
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

        private void FrmCostEstimation_Activated(object sender, EventArgs e)
        {
            MdlAuto.StrUpate = "1";
            MdlAuto.StrDelete = "1";
        }

        private void FillData(DataTable FillDt, String Event)
        {
        }

        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    //case "EstimateNo":
                    //  //  SW.SWComSearch("select a.EstimationNo,a.EstimationDate,a.CustCode,a.CustName,a.PartCode,a.PartName from Tbl_CostEstHd a where A.Accyear='" + MdlAuto.StrAccYear + "'", "CostEstimate", "a.EstimationNo", "a.EstimationDate", this, "where", "Estimation No", "Estimation Date", "Desc", "a.CustCode", "Customer Code", "a.CustName", "Customer Name", "a.PartCode", "Part Code", "a.PartName", "Part Name", "", "", "", 0, "");
                    //    break;

                    case "PreparedBy":
                        SW.SWComSearch("MarketingCallSearch", "COSTPERPARED", "PreparedBy", "", "", "", "", "", "", "", "", "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("MarketingCallSearch", "COSTAPPROVED", "ApprovedBy", "", "", "", "", "", "", "", "", "");
                        break;

                    case "ViewedBy":
                        SW.SWComSearch("MarketingCallSearch", "COSTVIEWED", "ViewedBy", "", "", "", "", "", "", "", "", "");
                        break;

                    case "Enquiry":
                        SW.SWComSearch("MarketingCallSearch", "COSTENQUIRY", "Enquiry", "", "", "", "", "", "", "", "", "");
                        break;

                    case "Material":
                        SW.SWComSearch("MarketingCallSearch", "COSTMATERIAL", "Material", "", "", "", "", "", "", "", "", "");
                        break;

                    case "Machine":
                        SW.SWComSearch("MarketingCallSearch", "COSTMACHINE", "Machine", "", "", "", "", "", "", "", "", "");
                        break;

                    case "Operation":
                        SW.SWComSearch("MarketingCallSearch", "COSTOPERATIONSEQ", "Operation", "", "", "", "", "", "", "", "", "");
                        break;

                    case "EstimateNo":
                        SW.SWComSearch("MarketingCallSearch", "COSTESTIMATION", "EstimateNo", MdlAuto.StrAccYear, TxtSCustomerName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;
                    case "Customers":
                        SW.SWComSearch("MarketingCallSearch", "COSTCUSTOMERNAME", "Customers", MdlAuto.StrAccYear, TxtSCostEstimationNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "EstimateNo":
                        TxtSCostEstimationNo.Text = FrmViewNew.listvar;
                        break;

                    case "Customers":
                        TxtSCustomerName.Text = FrmViewNew.ListSubVar;
                        TxtsCustomerCode.Text = FrmViewNew.listvar;
                        break;

                    case "PreparedBy":
                        TxtPrepare.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ApprovedBy":
                        TxtApprove.Text = FrmViewNew.ListSubVar;
                        break;

                    case "ViewedBy":
                        TxtReview.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Enquiry":
                        TxtEnquiryNo.Text = FrmViewNew.listvar;
                        TxtEnquiryDate.Text = FrmViewNew.ListSubVar;
                        TxtCustCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustName.Text = FrmViewNew.ListSubVar2;
                        TxtPartNo.Text = FrmViewNew.ListSubVar3;
                        TxtPartName.Text = FrmViewNew.ListSubVar4;
                        break;

                    case "Material":
                        int RowCount = GrdMaterial.RowSel;
                        //if ((GrdMaterial.Row + 1) == RowCount)
                        //{
                            if (SW.SWFlexGridCheckReapted(GrdMaterial, FrmViewNew.listvar, 1))
                            {
                                GrdMaterial[RowCount, 1] = FrmViewNew.listvar;
                                GrdMaterial[RowCount, 2] = FrmViewNew.ListSubVar;
                                GrdMaterial[RowCount, 3] = FrmViewNew.ListSubVar1;
                            }
                            else
                            {
                                MessageBox.Show("This Material Already Exists", SW.strCompanyName);
                            }
                        break;

                    case "Operation":
                        int CurRow = GrdOperation.RowSel;
                            if (SW.SWFlexGridCheckReapted(GrdOperation, FrmViewNew.listvar, 1))
                            {
                                GrdOperation[CurRow, "OperationSequence"] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This  Operation Already Exists", SW.strCompanyName);
                            }
                        break;
                    case "Machine":
                        int RowCounts = GrdMaterial.Rows.Count;
                        GrdOperation[RowCounts - 1 , 2] = FrmViewNew.ListSubVar;
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayHeaderTable(string CostEstimationNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.CostEstSelect("SelectHd", CostEstimationNo,"","","","","");
                if (dt.Rows.Count > 0)
                {
                    TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(dt.Rows[0]["CostEstimationDate"]) == "")
                    {
                        TxtEstimationDate.Text = "";
                    }
                    else
                    {
                        TxtEstimationDate.Text = Convert.ToDateTime(dt.Rows[0]["CostEstimationDate"]).ToString("dd/MM/yyyy");
                    }
                    TxtEnquiryNo.Text = dt.Rows[0]["EnquiryNo"].ToString();
                    TxtEnquiryDate.Text = (Convert.ToDateTime(SW.SWGet_Name("EnquiryDate", "Tbl_EnquiryHd", "EnquiryNo", dt.Rows[0]["EnquiryNo"].ToString())).ToString("dd/MM/yyyy"));
                    TxtCustCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHd", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    TxtPartNo.Text = dt.Rows[0]["PartCode"].ToString();
                    TxtPartName.Text = SW.SWGet_Name("PartName", "Tbl_Enquirydt", "PartNo", dt.Rows[0]["PartCode"].ToString());
                    TxtRawCost.Text = dt.Rows[0]["RmCost"].ToString();
                    TxtProCost.Text = dt.Rows[0]["ProcessCost"].ToString();
                    TxtManCost.Text = dt.Rows[0]["ManufactureCost"].ToString();
                    TxtMatPer.Text = dt.Rows[0]["MatCarringPer"].ToString();
                    TxtMatCost.Text = dt.Rows[0]["MatCarringCost"].ToString();
                    TxtOverPer.Text = dt.Rows[0]["OverheadPer"].ToString();
                    TxtOverAmt.Text = dt.Rows[0]["OverheadCost"].ToString();
                    TxtProPer.Text = dt.Rows[0]["ProfitPer"].ToString();
                    TxtProAmt.Text = dt.Rows[0]["ProfitCost"].ToString();
                    TxtRejPer.Text = dt.Rows[0]["RejectionPer"].ToString();
                    TxtRejAmt.Text = dt.Rows[0]["RejectionCost"].ToString();
                    TxtTotalCost.Text = dt.Rows[0]["TotalCost"].ToString();
                    TxtPrepare.Text = dt.Rows[0]["PreparedBy"].ToString();
                    TxtReview.Text = dt.Rows[0]["ReviewedBy"].ToString();
                    TxtApprove.Text = dt.Rows[0]["ApprovedBy"].ToString();
                    TxtPackingCost.Text = dt.Rows[0]["PackingCost"].ToString();
                    TxtTransportCost.Text = dt.Rows[0]["TransportCost"].ToString();
                    TxtInspectionCost.Text = dt.Rows[0]["InspectionCost"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
         public void DisplayRmCostInner(string CostEstimationNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.CostEstSelect("SelectCost", CostEstimationNo, "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtRMBasicCost.Text = dt.Rows[0]["BasicCost"].ToString();
                    TxtEdPer.Text = dt.Rows[0]["EdPer"].ToString();
                    TxtEDAmt.Text = dt.Rows[0]["EdAmt"].ToString();
                    TxtCessPer.Text = dt.Rows[0]["CessPer"].ToString();
                    TxtCessAmt.Text = dt.Rows[0]["CessAmt"].ToString();
                    TxtSHCessPer.Text = dt.Rows[0]["CessPer1"].ToString();
                    TxtSHCessAmt.Text = dt.Rows[0]["CessAmt1"].ToString();
                    CmbTaxType.Text = dt.Rows[0]["TaxType"].ToString();
                    TxtTaxPer.Text = dt.Rows[0]["TaxPer"].ToString();
                    TxtTaxAmt.Text = dt.Rows[0]["TaxAmt"].ToString();
                    TxtSlitting.Text = dt.Rows[0]["SlitPer"].ToString();
                    TxtTransit.Text = dt.Rows[0]["SlitAmt"].ToString();
                    TxtOthers.Text = dt.Rows[0]["Other"].ToString();
                    TxtLandedKg.Text = dt.Rows[0]["TotRmCost"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayDtTable(string CostEstimationNo)
        {
            try
            {
                DataTable dt = new DataTable();
                GrdMaterial.Rows.Count = 2;
                dt = BL.CostEstSelect("SelectMain", CostEstimationNo, "", "", "", "", "");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GrdMaterial.Rows.Add();
                    GrdMaterial[i + 1, 1] = dt.Rows[i]["MaterialCode"].ToString();
                    GrdMaterial[i + 1, 2] = dt.Rows[i]["MaterialName"].ToString();
                    GrdMaterial[i + 1, 3] = dt.Rows[i]["Uom"].ToString();
                    GrdMaterial[i + 1, 4] = dt.Rows[i]["Rate"].ToString();
                    GrdMaterial[i + 1, 6] = dt.Rows[i]["LandCost"].ToString();
                    GrdMaterial[i + 1, 8] = dt.Rows[i]["CompCost"].ToString();
                    GrdMaterial[i + 1, 9] = dt.Rows[i]["OfCompCost"].ToString();
                    GrdMaterial[i + 1, 10] = dt.Rows[i]["RMReq"].ToString();
                    GrdMaterial[i + 1, 11] = dt.Rows[i]["ScrapWeight"].ToString();
                    GrdMaterial[i + 1, 12] = dt.Rows[i]["ScrapCost"].ToString();
                    GrdMaterial[i + 1, 13] = dt.Rows[i]["NetRMCost"].ToString();
                    GrdMaterial[i + 1, 5] = "Click";
                    GrdMaterial[i + 1, 7] = "Click";

                }
                SW.SWRowHeaderNocomp(GrdOperation);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayDtTable1(string CostEstimationNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.CostEstSelect("SelectDt", CostEstimationNo, "", "", "", "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        GrdMaterialSpeci.Rows.Add();
                        TxtMaterialCode.Text = dt.Rows[i]["MaterialCode"].ToString();
                        TxtMaterialName.Text = dt.Rows[i]["MaterialName"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[0].Value = dt.Rows[i]["MaterialSpecification"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[1].Value = dt.Rows[i]["Parameter1"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[2].Value = dt.Rows[i]["Parameter2"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[3].Value = dt.Rows[i]["Parameter3"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[4].Value = dt.Rows[i]["UOM1"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[5].Value = dt.Rows[i]["UOM2"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[6].Value = dt.Rows[i]["UOM3"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[7].Value = dt.Rows[i]["Specification1"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[8].Value = dt.Rows[i]["Specification2"].ToString();
                        GrdMaterialSpeci.Rows[i].Cells[9].Value = dt.Rows[i]["Specification3"].ToString();
                    }
                }
                SW.SWRowHeaderNo(GrdMaterialSpeci);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayInner(string CostEstimationNo)
        {
            try
            {
                 DataTable dt = new DataTable();
                 GrdOperation.Rows.Count = 1;
                dt = BL.CostEstSelect("SelectInn", CostEstimationNo, "", "", "", "", "");
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                        GrdOperation.Rows.Add();
                        GrdOperation[i + 1, 1] = dt.Rows[i]["OperationSeq"].ToString();
                        GrdOperation[i + 1, 2] = dt.Rows[i]["Machine"].ToString();
                        GrdOperation[i + 1, 3] = dt.Rows[i]["ToolingCost"].ToString();
                        GrdOperation[i + 1, 5] = dt.Rows[i]["NoofTools"].ToString();
                        GrdOperation[i + 1, 4] = dt.Rows[i]["OperationCost"].ToString();
                        TxtGauges.Text = dt.Rows[i]["Gauges"].ToString();
                        TxtTotCost.Text = dt.Rows[i]["TotalCost"].ToString();
                        TxtTotToolCost.Text = dt.Rows[i]["TotalToolCost"].ToString();
                }
                SW.SWRowHeaderNocomp(GrdOperation);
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
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    GrdMaterial.Rows.Count = 1;
                    GrdOperation.Rows.Count = 1;
                    GrdOperation.Rows.Count = 2;
                    GrdMaterialSpeci.Rows.Clear();
                    GrdMaterial.Rows.Count = 2;
                    TxtEnquiryNo.Focus();
                    TxtRMBasicCost.Clear(); TxtEdPer.Clear(); TxtEDAmt.Clear(); TxtCessPer.Clear(); TxtCessAmt.Clear(); TxtSHCessPer.Clear();
                    TxtSHCessAmt.Clear(); CmbTaxType.SelectedIndex = 0; TxtTaxPer.Clear(); TxtTaxAmt.Clear(); TxtSlitting.Clear(); TxtTransit.Clear();
                    TxtOthers.Clear(); TxtLandedKg.Clear();
                    int CurrentRow = GrdMaterial.Row;
                    GrdMaterial[CurrentRow, 5] = "Click";
                    GrdMaterial[CurrentRow, 7] = "Click";
                    FillGrid();
                    CodeGen();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }       
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                TxtSCostEstimationNo.Clear();
                FillGrid();
                TxtSCostEstimationNo.Focus();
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
                if (TxtEstimationNo.Text == "")
                {
                    MessageBox.Show("Estimation No should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtEstimationNo.Focus();
                }
                else
                {
                    if (SW.ValidateForm(this))
                    {
                        if ((SW.SWFlxGridValidate(GrdMaterial)))
                        {
                            if ((SW.SWFlxGridValidate(GrdOperation)))
                            {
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
                MessageBox.Show(ex.Message.ToString());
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
            DataTable DtData1 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            string com = TxtEstimationNo.Text + "/" + TxtAccYear.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("CostEstimationNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("MaterialName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("LandCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("CompCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("OfCompCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("RMReq", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScrapWeight", typeof(string)));
            DtData.Columns.Add(new DataColumn("ScrapCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("NetRMCost", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));

            DtData1.Columns.Add(new DataColumn("CostEstimationNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("OperationSeq", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Machine", typeof(string)));
            DtData1.Columns.Add(new DataColumn("ToolingCost", typeof(string)));
            DtData1.Columns.Add(new DataColumn("NoofTools", typeof(string)));
            DtData1.Columns.Add(new DataColumn("OperationCost", typeof(string)));
            DtData1.Columns.Add(new DataColumn("Gauges", typeof(double)));
            DtData1.Columns.Add(new DataColumn("TotalCost", typeof(double)));
            DtData1.Columns.Add(new DataColumn("TotalToolCost", typeof(double)));
            DtData1.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData1.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINo", typeof(int)));
          
            DRow = DtData1.NewRow();
            for (int i = 0; i < GrdMaterial.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["CostEstimationNo"] = Convert.ToString(com);
                DRow["MaterialCode"] = Convert.ToString(GrdMaterial[i + 1, 1]);
                DRow["MaterialName"] = Convert.ToString(GrdMaterial[i + 1, 2]);
                DRow["Uom"] = Convert.ToString(GrdMaterial[i + 1, 3]);
                DRow["Rate"] = Convert.ToDouble(GrdMaterial[i + 1, 4]);
                DRow["LandCost"] = Convert.ToString(GrdMaterial[i + 1, 6]);
                DRow["CompCost"] = Convert.ToString(GrdMaterial[i + 1, 8]);
                DRow["OfCompCost"] = Convert.ToString(GrdMaterial[i + 1, 9]);
                DRow["RMReq"] = Convert.ToString(GrdMaterial[i + 1, 10]);
                DRow["ScrapWeight"] = Convert.ToString(GrdMaterial[i + 1, 11]);
                DRow["ScrapCost"] = Convert.ToString(GrdMaterial[i + 1, 12]);
                DRow["NetRMCost"] = Convert.ToString(GrdMaterial[i + 1, 13]);
                DRow["SINo"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            for (int j = 0; j < GrdOperation.Rows.Count - 1;  j++)
            {
                DRow1 = DtData1.NewRow();
                DRow1["CostEstimationNo"] = Convert.ToString(com);
                DRow1["OperationSeq"] = Convert.ToString(GrdOperation[j + 1, 1]);
                DRow1["Machine"] = Convert.ToString(GrdOperation[j+ 1, 2]);
                DRow1["ToolingCost"] = Convert.ToString(GrdOperation[j + 1, 3]);
                DRow1["NoofTools"] = Convert.ToString(GrdOperation[j + 1, 4]);
                DRow1["OperationCost"] = Convert.ToString(GrdOperation[j + 1, 5]);
                DRow1["Gauges"] = Convert.ToString(TxtGauges.Text)==""?0.00 :Convert.ToDouble(TxtGauges.Text);
                DRow1["TotalCost"] = Convert.ToDouble(TxtTotCost.Text);
                DRow1["TotalToolCost"] = Convert.ToDouble(TxtTotToolCost.Text);
                DRow1["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                DRow1["EntryDatetime"] = SW.SWDateNow();
                DRow1["SINo"] = Convert.ToInt32(j + 1);
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
            }
                DtAllocate2 = DtData2;
                DtAllocate3 = DtData3;

                DtInsert = BL.BCostEstimation(com.ToString(), TxtEstimationDate.Text, TxtEnquiryNo.Text, TxtCustCode.Text,
                TxtPartNo.Text, TxtRawCost.Text, TxtProCost.Text, TxtManCost.Text, TxtMatPer.Text, TxtMatCost.Text, TxtOverPer.Text, TxtOverAmt.Text, TxtProPer.Text, 
                TxtProAmt.Text, TxtRejPer.Text, TxtRejAmt.Text, TxtTotalCost.Text, TxtPrepare.Text, TxtReview.Text, 
                TxtApprove.Text,TmpInc, SWOT_MFG.MdlAuto.StrUserName,(Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType,
                DtAllocate, DtAllocate1, DtAllocate2, TxtAccYear.Text, TxtPackingCost.Text, TxtTransportCost.Text, TxtInspectionCost.Text, DtAllocate3);

            //Error Status
            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                SW.SWCntrlsClear(this);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                TxtRMBasicCost.Clear();TxtEdPer.Clear();TxtEDAmt.Clear();TxtCessPer.Clear();TxtCessAmt.Clear();TxtSHCessPer.Clear();
                TxtSHCessAmt.Clear();CmbTaxType.SelectedIndex = 0;TxtTaxPer.Clear();TxtTaxAmt.Clear();TxtSlitting.Clear();TxtTransit.Clear();
                TxtOthers.Clear();TxtLandedKg.Clear();
                GrdMaterial.Rows.Count = 1;
                GrdMaterial.Rows.Count = 2;
                GrdOperation.Rows.Count = 1;
                GrdOperation.Rows.Count = 2;
                CodeGen();
                FillGrid();
                
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }
        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            GrdSCostEst.Rows.Count = 1;
            sShow();
            Filldt = BL.CostEstSelect("Fill", "", "", "", "", "","");
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    GrdSCostEst.Rows.Add();
                    //GrdSCostEst[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    GrdSCostEst[i + 1, 1] = Filldt.Rows[i]["CostEstimationNo"].ToString();
                    GrdSCostEst[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["CostEstimationDate"]).ToString("dd/MM/yyyy");
                    GrdSCostEst[i + 1, 3] = Filldt.Rows[i]["CustomerCode"].ToString();
                    //GrdSCostEst[i + 1, 4] = Filldt.Rows[i]["CustomerName"].ToString();
                    GrdSCostEst[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                }

                SW.SWRowHeaderNocomp(GrdSCostEst);

            }
        }

        private void Stringcheck()
        {
            for (int i = 0; i < GrdMaterial.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdMaterial[i + 1, 4]) == "")
                {
                    GrdMaterial[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(GrdMaterial[i + 1, 6]) == "")
                {
                    GrdMaterial[i + 1, 6] = "0.00";
                }
                if (Convert.ToString(GrdMaterial[i + 1, 8]) == "")
                {
                    GrdMaterial[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(GrdMaterial[i + 1, 9]) == "")
                {
                    GrdMaterial[i + 1, 9] = "0.00";
                }
                if (Convert.ToString(GrdMaterial[i + 1, 10]) == "")
                {
                    GrdMaterial[i + 1, 10] = "0.00";
                }
            }
        }
        private void Stringcheck1()
        {
            for (int i = 0; i < GrdOperation.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GrdOperation[i + 1, 3]) == "")
                {
                    GrdOperation[i + 1, 3] = "0.00";
                }
                if (Convert.ToString(GrdOperation[i + 1, 4]) == "")
                {
                    GrdOperation[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(GrdOperation[i + 1, 5]) == "")
                {
                    GrdOperation[i + 1, 5] = "0.00";
                }
            }
        }

        private void GrdMaterial_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdMaterial.Row;

            if (GrdMaterial.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        //  e.Handled = true;
                    }
                }
                //  e.Handled = true;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (GrdMaterial.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdMaterial);
                    SW.SWRowHeaderNocomp(GrdMaterial);
                }
            }
         
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdMaterial);
                SW.SWRowHeaderNocomp(GrdMaterial);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdMaterial, GrdMaterial.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdMaterial);
            }
        }

        private void GrdMaterial_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNocomp(GrdMaterial);
        }

        private void GrdMaterial_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
             SW.SWRowHeaderNocomp(GrdMaterial);
        }

        private void GrdMaterial_Validated(object sender, EventArgs e)
        {
            SubTotal();
        }

        private void SubTotal()
        {
             Double RmCost = 0, ScrapCost = 0, NetAmount = 0, NetAmount1 = 0, temp = 0;
             int currentrow = GrdMaterial.Row;
             if (currentrow >= 1)
             {
                 if (TxtEstimationNo.Text != "")
                 {
                     for (int i = 0; i < GrdMaterial.Rows.Count - 1; i++)
                     {
                         RmCost = Convert.ToDouble(GrdMaterial[currentrow, 8]);
                         ScrapCost = Convert.ToDouble(GrdMaterial[currentrow, 12]);
                         NetAmount = Convert.ToDouble(RmCost - ScrapCost);
                         GrdMaterial[currentrow, 13] = Convert.ToDouble(NetAmount);
                         NetAmount1 = NetAmount1 + Convert.ToDouble(GrdMaterial[currentrow, 13]);
                         TxtRawCost.Text = NetAmount1.ToString();
                         temp = Convert.ToDouble(TxtRawCost.Text); // +Convert.ToDouble(TxtProCost.Text);
                         if (!String.IsNullOrEmpty(TxtProCost.Text))
                         {
                             temp += Convert.ToDouble(TxtProCost.Text);
                         }

                         TxtManCost.Text = temp.ToString();

                         CalculateNetTotal();
                     }
                 }
             }
        }

        private void SubTotalConversion()
        {
            Double OperationCost = 0, ToolingCost = 0, NetAmt = 0, NetAmt1 = 0, temp = 0;
              int currentrow = GrdMaterial.Row;
              if (currentrow >= 1)
              {
                  if (TxtEstimationNo.Text != "")
                  {
                      for (int i = 0; i < GrdOperation.Rows.Count - 1; i++)
                      {
                          ToolingCost = Convert.ToDouble(GrdOperation[currentrow,3]);

                          NetAmt = NetAmt + Convert.ToDouble(GrdOperation[currentrow, 3]);
                          TxtTotToolCost.Text = NetAmt.ToString();

                          OperationCost = Convert.ToDouble(GrdOperation[currentrow, 4]);
                          NetAmt1 = NetAmt1 + Convert.ToDouble(GrdOperation[currentrow, 4]);

                          TxtProCost.Text = NetAmt1.ToString();
                          TxtTotCost.Text = NetAmt1.ToString();
                          if (TxtRawCost.Text == "")
                          {
                              TxtRawCost.Text = "0.00";
                              //TxtProCost.Text = "0.00";
                          }
                          temp = Convert.ToDouble(TxtRawCost.Text) + Convert.ToDouble(TxtProCost.Text);
                          TxtManCost.Text = temp.ToString();
                          CalculateNetTotal();
                      }
                  }
              }
        }

        private void CalculateNetTotal()
        {
            digit();
            if (Convert.ToDouble(TxtManCost.Text) > 0)
            {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (TxtMatPer.Text != "")
                {
                    Double MatCarPer = Convert.ToDouble(TxtMatPer.Text);
                    Double MatCarAmt = MatCarPer * ((Convert.ToDouble(TxtManCost.Text)) / 100);
                    TxtMatCost.Text = STCOM.STRndFormatNo(MatCarAmt, 2).ToString();
                }
                if (TxtOverPer.Text != "")
                {
                    Double OverHeadPer = Convert.ToDouble(TxtOverPer.Text);
                    Double OverAmt = OverHeadPer * ((Convert.ToDouble(TxtManCost.Text)) / 100);
                    TxtOverAmt.Text = STCOM.STRndFormatNo(OverAmt, 2).ToString();
                }
                if (TxtProPer.Text != "")
                {
                    Double ProPer = Convert.ToDouble(TxtProPer.Text);
                    //Double ProAmt = ProPer * ((Convert.ToDouble(TxtManCost.Text)) / 100);
                    Double ProAmt = ProPer * ((Convert.ToDouble(TxtOverAmt.Text)) / 100);
                    TxtProAmt.Text = ProAmt.ToString();
                }
                if (TxtRejPer.Text != "")
                {
                    Double RejPer = Double.Parse(TxtRejPer.Text);
                    Double RejAmt = RejPer * ((Convert.ToDouble(TxtManCost.Text)) / 100);
                    TxtRejAmt.Text = STCOM.STRndFormatNo(RejAmt, 2).ToString();
                }

                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtManCost.Text) + Convert.ToDouble(TxtMatCost.Text) + Convert.ToDouble(TxtOverAmt.Text) + Convert.ToDouble(TxtProAmt.Text) + Convert.ToDouble(TxtRejAmt.Text));
                TxtTotalCost.Text = NetAmt.ToString();
            }
            else
            {
                TxtMatCost.Text = "0.00";
                TxtOverAmt.Text = "0.00";
                TxtProAmt.Text = "0.00";
                TxtRejAmt.Text = "0.00";
                TxtManCost.Text = "0.00";
                TxtTotalCost.Text = "0.00";
                TxtProCost.Text = "0.00";
            }
        }
        public void RMCostTotal()
        {
                SWOT_MFG.SWOTCommon STCOM = new SWOT_MFG.SWOTCommon();
                if (TxtEdPer.Text != "" && TxtRMBasicCost.Text!="")
                {
                    TxtEDAmt.Text = STCOM.STRndFormatNo(((Convert.ToDouble(TxtEdPer.Text) / 100) * Convert.ToDouble(TxtRMBasicCost.Text)), 2).ToString();
                }
                if (TxtCessPer.Text != "" && TxtEDAmt.Text!="")
                {
                    TxtCessAmt.Text = STCOM.STRndFormatNo(((Convert.ToDouble(TxtCessPer.Text) / 100) * Convert.ToDouble(TxtEDAmt.Text)),2).ToString();
                }
                if (TxtSHCessPer.Text != "" && TxtEDAmt.Text != "")
                {
                    TxtSHCessAmt.Text = STCOM.STRndFormatNo(((Convert.ToDouble(TxtSHCessPer.Text) / 100) * Convert.ToDouble(TxtEDAmt.Text)), 2).ToString();
                }

                if (TxtRMBasicCost.Text != "" && TxtEDAmt.Text != "" && TxtCessAmt.Text != "" && TxtSHCessAmt.Text != "" && TxtTaxPer.Text!="")
                {
                    TxtTaxAmt.Text = STCOM.STRndFormatNo(((Convert.ToDouble(TxtTaxPer.Text) / 100) * (Convert.ToDouble(TxtRMBasicCost.Text) + Convert.ToDouble(TxtEDAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtSHCessAmt.Text))), 2).ToString();
                }

                if (TxtRMBasicCost.Text != "" && TxtEDAmt.Text != "" && TxtCessAmt.Text != "" && TxtSHCessAmt.Text != "" && TxtSlitting.Text != "")
                {
                    TxtTransit.Text = STCOM.STRndFormatNo(((Convert.ToDouble(TxtSlitting.Text) / 100) * (Convert.ToDouble(TxtRMBasicCost.Text) + Convert.ToDouble(TxtEDAmt.Text) + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtSHCessAmt.Text))), 2).ToString();
                }
                if (TxtRMBasicCost.Text != "" && TxtEDAmt.Text != "" && TxtCessAmt.Text != "" && TxtSHCessAmt.Text != "" && TxtTransit.Text != "" && TxtOthers.Text != "" && TxtTaxAmt.Text != "")
                {
                    TxtLandedKg.Text = STCOM.STRndFormatNo(((Convert.ToDouble(TxtTransit.Text) + (Convert.ToDouble(TxtRMBasicCost.Text) /*+ Convert.ToDouble(TxtEDAmt.Text)*/ + Convert.ToDouble(TxtOthers.Text) + Convert.ToDouble(TxtTaxAmt.Text) /* + Convert.ToDouble(TxtCessAmt.Text) + Convert.ToDouble(TxtSHCessAmt.Text)*/))), 2).ToString();
                }
                else
                {
                    TxtRMBasicCost.Text = "0.00";
                    TxtEDAmt.Text = "0.00";
                    TxtCessAmt.Text = "0.00";
                    TxtSHCessAmt.Text = "0.00";
                    TxtSlitting.Text = "0.00";
                    TxtOthers.Text = "0.00";
                    TxtTaxAmt.Text = "0.00";
                    TxtLandedKg.Text = "0.00";
                    TxtEdPer.Text = "0.00";
                    TxtCessPer.Text = "0.00";
                    TxtSHCessPer.Text = "0.00";
                    TxtTaxPer.Text = "0.00";
                    TxtTransit.Text = "0.00";
                    TxtProCost.Text = "0.00";
                }

        }

        private void digit()
        {
            if (TxtRawCost.Text == "") TxtRawCost.Text = "0.00";
            if (TxtManCost.Text == "") TxtManCost.Text = "0.00";

            if (TxtMatPer.Text == "") TxtMatPer.Text = "0.00";
            if (TxtMatCost.Text == "") TxtMatCost.Text = "0.00";
            if (TxtProCost.Text == "") TxtProCost.Text = "0.00";

            if (TxtOverPer.Text == "") TxtOverPer.Text = "0.00";
            if (TxtOverAmt.Text == "") TxtOverAmt.Text = "0.00";
            if (TxtProPer.Text == "") TxtProPer.Text = "0.00";
            if (TxtProAmt.Text == "") TxtProAmt.Text = "0.00";

            if (TxtRejPer.Text == "") TxtRejPer.Text = "0.00";
            if (TxtRejAmt.Text == "") TxtRejAmt.Text = "0.00";
            if (TxtTotalCost.Text == "") TxtTotalCost.Text = "0.00";

            if (TxtPackingCost.Text == "") TxtPackingCost.Text = "0.00";
            if (TxtInspectionCost.Text == "") TxtInspectionCost.Text = "0.00";
            if (TxtTransportCost.Text == "") TxtTransportCost.Text = "0.00";
            if (TxtProCost.Text == "") TxtProCost.Text = "0.00"; 

        }

        private void GrdOperation_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = GrdMaterial.Row;
            if (GrdMaterial.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (GrdOperation.ColSel == 1)
                        {
                            Callsearch("Operation");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                            FrmV.Show(this);
                        }
                        else if (GrdOperation.ColSel == 2)
                        {
                            Callsearch("Machine");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                            FrmV.Show(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        //  e.Handled = true;
                    }
                }
                //  e.Handled = true;
            }

            if (e.KeyCode == Keys.F2)
            {
                if (GrdMaterial.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdMaterial);
                    SW.SWRowHeaderNocomp(GrdMaterial);
                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(GrdMaterial);
                SW.SWRowHeaderNocomp(GrdMaterial);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdMaterial, GrdMaterial.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdMaterial);
            }

        }

        private void GrdOperation_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
             SW.SWRowHeaderNocomp(GrdOperation);
        }

        private void GrdOperation_Validated(object sender, EventArgs e)
        {
            SubTotalConversion();
        }

        private void TxtSCostEstimationNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                Callsearch("EstimateNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                FrmV.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostEstimationNo_Enter(object sender, EventArgs e)
        {
            if (TxtSCostEstimationNo.Text == "Press F1 For Choose")
            {
                TxtSCostEstimationNo.Text = "";
                TxtSCostEstimationNo.ForeColor = Color.Gray;
            }
        }

        private void TxtSCostEstimationNo_Leave(object sender, EventArgs e)
        {
            if (TxtSCostEstimationNo.Text.Length == 0)
            {
                TxtSCostEstimationNo.Text = "Press F1 For Choose";
                TxtSCostEstimationNo.ForeColor = Color.Gray;

            }
        }

        private void TxtSCostEstimationNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("EstimateNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCostEstimationNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("EstimateNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSEstNo_TextChanged(object sender, EventArgs e)
        {
        }

        private void GrdSCostEst_Click(object sender, DataGridViewCellEventArgs e)
        {
            
        }

        private void DTP1_ValueChanged(object sender, EventArgs e)
        {
            try
            {
                TxtEstimationDate.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");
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
                TxtEnquiryDate.Text = Convert.ToDateTime(DTP2.Text).ToString("dd/MM/yyyy");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCostEst_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            try
            {
                   SW.SWRowHeaderNocomp(GrdSCostEst);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdSCostEst_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            try
            {
                 SW.SWRowHeaderNocomp(GrdSCostEst);
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TbCtrlCostEstimation_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TbCtrlCostEstimation.SelectedTab.Text == "Edit")
                {
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, "Cancel");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    filter();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    GrdMaterial.Rows.Count = 1;
                    GrdMaterial.Rows.Count = 2;
                    GrdOperation.Rows.Count = 1;
                   // GrdOperation.Rows.Count = 2;
                    FillGrid();
                    CodeGen();
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                        DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                        filter();
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        this.CurrentPageIndex = 1;
                        TxtPageNo.Text = CurrentPageIndex.ToString();
                        GrdMaterial.Rows.Count = 1;
                        GrdMaterial.Rows.Count = 2;
                        GrdOperation.Rows.Count = 1;
                      //  GrdOperation.Rows.Count = 2;
                        FillGrid();
                        CodeGen();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnquiryNo_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnquiryNo_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    lblhelp.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Enquiry");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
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

        private void TxtEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrepare_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("PreparedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrepare_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LHLHELP16.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrepare_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LHLHELP16.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPrepare_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("PreparedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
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

        private void TxtPrepare_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("PreparedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReview_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ViewedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReview_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LHLHELP15.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReview_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LHLHELP15.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtReview_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ViewedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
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

        private void TxtReview_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ViewedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprove_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprove_Enter(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LHLHELP17.Visible = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprove_Leave(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    LHLHELP17.Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtApprove_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ApprovedBy");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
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

        private void TxtApprove_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("ApprovedBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtGauges_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtGauges.Text), e);
        }

        private void TxtTotCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtTotCost.Text), e);
        }

        private void TxtTotToolCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtTotToolCost.Text), e);
        }

        private void TxtMatCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtMatCost.Text), e);
        }

        private void TxtOverAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtOverAmt.Text), e);
        }

        private void TxtProAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtProAmt.Text), e);
        }

        private void TxtRejAmt_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRejAmt.Text), e);
        }

        private void TxtRawCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRawCost.Text), e);
        }

        private void TxtProCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtProCost.Text), e);
        }

        private void TxtManCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtManCost.Text), e);
        }

        private void TxtTotalCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtTotalCost.Text), e);
        }

        private void TxtMatPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtMatPer.Text), e);
        }

        private void TxtOverPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtOverPer.Text), e);
        }

        private void TxtProPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtProPer.Text), e);
        }

        private void TxtRejPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.SWNumeric(Convert.ToString(TxtRejPer.Text), e);
        }

        private void TxtManCost_Enter(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtMatPer_Validating(object sender, CancelEventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtOverPer_Validating(object sender, CancelEventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtProPer_Validating(object sender, CancelEventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtRejPer_Validating(object sender, CancelEventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtRejPer_Enter(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void GrdMaterial_Enter(object sender, EventArgs e)
        {
            if (GrdMaterial.ColSel == 1)
            {
                lblhelp.Visible = true;
            }
            SubTotal();
            SubTotalConversion();
        }

        private void TxtTotalCost_Enter(object sender, EventArgs e)
        {
            CalculateNetTotal();
        }

        private void TxtPackingCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtPackingCost.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtTransportCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtTransportCost.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInspectionCost_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(Convert.ToString(TxtInspectionCost.Text), e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void RawMaterial_Click(object sender, EventArgs e)
        {

        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            int CurrentRow = GrdMaterial.Row;

            if (Convert.ToString(GrdMaterial[CurrentRow, 0]) != string.Empty)
            {
                string str = null;
                str = DataTab.ToString();
                if (st == "DtData2")
                {
                    GrdMaterialSpeci.Rows.Clear();
                    int inti = 0;
                    int intj = 0;
                    intj = DataTab.Rows.Count;
                    int intr = 0;
                    intr = 0;
                    for (inti = 0; inti <= intj - 1; inti++)
                    {
                        if ((DtData2.Rows[inti]["CostEstimationNo"].ToString() == TxtEstimationNo.Text + "/" + TxtAccYear.Text.Trim()) & (DtData2.Rows[inti]["MaterialCode"].ToString() == Convert.ToString(GrdMaterial[CurrentRow, 1])))
                        {
                            GrdMaterialSpeci.Rows.Add();
                            // GrdMaterialSpeci.Rows[intr].Cells[0].Value = Convert.ToDateTime(DataTab.Rows[inti]["ScheduleDate"]).ToString("dd/MM/yyyy");
                            GrdMaterialSpeci.Rows[intr].Cells[0].Value = DataTab.Rows[inti]["MaterialSpecification"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[1].Value = DataTab.Rows[inti]["Parameter1"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[2].Value = DataTab.Rows[inti]["Parameter2"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[3].Value = DataTab.Rows[inti]["Parameter3"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[4].Value = DataTab.Rows[inti]["UOM1"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[5].Value = DataTab.Rows[inti]["UOM2"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[6].Value = DataTab.Rows[inti]["UOM3"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[7].Value = DataTab.Rows[inti]["Specification1"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[8].Value = DataTab.Rows[inti]["Specification2"].ToString();
                            GrdMaterialSpeci.Rows[intr].Cells[9].Value = DataTab.Rows[inti]["Specification3"].ToString();
                            intr += 1;
                        }
                    }
                }
            }

        }

        private void GrdMaterial_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable dt = new DataTable();
                int Currentrow = GrdMaterial.Row;
                if (Currentrow != -2)
                {
                        if (GrdMaterial.ColSel == 5)
                        {
                            if (GrdMaterial.ColSel == 5)
                            {
                                if (GrdMaterial.ColSel == 5)
                                {
                                    if (Convert.ToDouble(GrdMaterial[Currentrow, 4]) > 0.00)
                                    {
                                        TxtMaterialCode.Text = Convert.ToString(GrdMaterial[Currentrow, 1]);
                                        TxtMaterialName.Text = Convert.ToString(GrdMaterial[Currentrow, 2]);
                                        GRPBox1.Visible = false;
                                        GrdMaterialSpeci.Visible = true;
                                        GrpInnMaterialSchedule.Visible = true;
                                        if (DtData1.Rows.Count >= 1)
                                        {
                                            FillInnerGrid(DtData2, "DtData2");
                                        }
                                        SubTotal();
                                        Visiblefalse();
                                        GrpInnMaterialSchedule.Visible = true;
                                        grpBox2.Visible = false;
                                        groupBox1.Visible = false;
                                    }
                                    else
                                    {
                                        GrdMaterial.Col = 4;
                                        MessageBox.Show("Enter Rate", SW.strCompanyName);
                                    }
                                }
                            }
                        }
                        else if (GrdMaterial.ColSel == 7)
                        {
                            //TxtMaterialCode.Text = Convert.ToString(GrdMaterial[Currentrow, 1]);
                            //TxtMaterialName.Text = Convert.ToString(GrdMaterial[Currentrow, 2]);
                            RMCostTotal();
                            GRPBox1.Visible = false;
                            GrpInnMaterialSchedule.Visible = false;
                            grpBox2.Visible = true;
                            panel2.Visible = true;
                            //GrdMaterialSpeci.Visible = true;
                            //GrpInnMaterialSchedule.Visible = true;
                            //if (DtData1.Rows.Count >= 0)
                            //{
                            //    FillInnerGrid(DtData2, "DtData2");
                            //}
                            //InnerTotal();
                            //Visiblefalse();
                            //GrpInnMaterialSchedule.Visible = false;
                            //grpBox2.Visible = false;
                        }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnMatCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                GrdMaterialSpeci.Rows.Clear();
                //GrdMaterial.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                GRPBox1.Visible = true;
                groupBox1.Visible = true;
                CodeGen();
               // FillGrid("Fill");
                //GrdMaterial.Rows.Count = 2;
                int CurrentRow = GrdMaterial.Row;
                if (CurrentRow >= 0)
                {
                    GrdMaterial[CurrentRow, 5] = "Click";
                    GrdMaterial[CurrentRow, 7] = "Click";
                }
                //textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");

            }
          
        }

        private void button2_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                StrAction = "Cancel";
                SW.SWFormButtonStatus(this, StrAction);
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                GrdMaterialSpeci.Rows.Clear();
                TxtRMBasicCost.Clear(); TxtEdPer.Clear(); TxtEDAmt.Clear(); TxtCessPer.Clear(); TxtCessAmt.Clear(); TxtSHCessPer.Clear();
                TxtSHCessAmt.Clear(); CmbTaxType.SelectedIndex = 0; TxtTaxPer.Clear(); TxtTaxAmt.Clear(); TxtSlitting.Clear(); TxtTransit.Clear();
                TxtOthers.Clear(); TxtLandedKg.Clear();
                //GrdMaterial.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                BtnSubmit.Text = "&Submit";
                StrAction = "Save";
                GRPBox1.Visible = true;
                groupBox1.Visible = true;
                // FillGrid("Fill");
                //GrdMaterial.Rows.Count = 2;
                int CurrentRow = GrdMaterial.Row;
                if (CurrentRow >= 0)
                {
                    GrdMaterial[CurrentRow, 5] = "Click";
                    GrdMaterial[CurrentRow, 7] = "Click";
                }
                //textreadonly(TxtLocationCode, TxtSupCode, TxtPONo, "add");

            }
        }
        
        private void GrdMaterial_Leave(object sender, EventArgs e)
        {
            if (GrdMaterial.ColSel == 1)
            {
                lblhelp.Visible = true;
            }
            SubTotal();
            SubTotalConversion();
        }

        private void GrdMaterial_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                if (GrdMaterial.ColSel == 1)
                {
                    Callsearch("Material");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }

            }

        }

        private void GrdOperation_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdOperation.ColSel == 1)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
                else if (GrdOperation.ColSel == 2)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void GrdOperation_Enter(object sender, EventArgs e)
        {
            if (GrdOperation.ColSel == 1)
            {
                lblhelp.Visible = true;
            }
            SubTotal();
            SubTotalConversion();
        }

        private void GrdOperation_Leave(object sender, EventArgs e)
        {
            if (GrdOperation.ColSel == 1)
            {
                lblhelp.Visible = true;
            }
            SubTotal();
            SubTotalConversion();
        }

        private void GrdOperation_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                if (GrdOperation.ColSel == 1)
                {
                    Callsearch("Operation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }
                else if (GrdOperation.ColSel == 2)
                {
                    Callsearch("Machine");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.Show(this);
                }

            }
        }
        public void DataTable_Read()
        {
            DRow3 = DtData3.NewRow();
            DRow3["CostEstimationNo"] = Convert.ToString(TxtEstimationNo.Text + '/' + TxtAccYear.Text);
            DRow3["BasicCost"] = Convert.ToString(TxtRMBasicCost.Text);
            DRow3["EdPer"] = Convert.ToString(TxtEdPer.Text);
            DRow3["EdAmt"] = Convert.ToString(TxtEDAmt.Text);
            DRow3["CessPer"] = Convert.ToString(TxtCessPer.Text);
            DRow3["CessAmt"] = Convert.ToString(TxtCessAmt.Text);
            DRow3["CessPer1"] = Convert.ToString(TxtSHCessPer.Text);
            DRow3["CessAmt1"] = Convert.ToString(TxtSHCessAmt.Text);
            DRow3["TaxType"] = Convert.ToString(CmbTaxType.Text);
            DRow3["TaxPer"] = Convert.ToString(TxtTaxPer.Text);
            DRow3["TaxAmt"] = Convert.ToString(TxtTaxAmt.Text);
            DRow3["SlitPer"] = Convert.ToString(TxtSlitting.Text);
            DRow3["SlitAmt"] = Convert.ToString(TxtTransit.Text);
            DRow3["Other"] = Convert.ToString(TxtOthers.Text);
            DRow3["TotRmCost"] = Convert.ToString(TxtLandedKg.Text);
            DRow3["SlNO"] = Convert.ToInt32(1);
            DtData3.Rows.Add(DRow3);
            DtAllocate3 = DtData3;

        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            try
            {
                DataTable_Read();
                Visibletrue();
                GRPBox1.Visible = true;
                groupBox1.Visible = true;
                int selectedRow = GrdMaterial.Row;
                GrdMaterial[selectedRow, 6] = TxtLandedKg.Text;

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Visibletrue()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = true;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = true;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = true;
            }


        }

        private void Visiblefalse()
        {
            foreach (Control ReadOblyFl in this.Controls)
            {
                if (ReadOblyFl is TextBox)
                    ((TextBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is Label)
                    ((Label)ReadOblyFl).Visible = false;
                if (ReadOblyFl is ComboBox)
                    ((ComboBox)ReadOblyFl).Visible = false;
                if (ReadOblyFl is DateTimePicker)
                    ((DateTimePicker)ReadOblyFl).Visible = false;
            }
        }

        private void GrdMaterial_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (GrdMaterial.ColSel == 1)
                {
                    if (TxtEnquiryNo.Text != "")
                    {
                        Callsearch("Material");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                        FrmV.Show(this);
                    }
                    else
                    {
                        MessageBox.Show("Select EnquiryNo", SW.strCompanyName);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdMaterial_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }

        private void GrdOperation_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck1();
        }

        private void TxtRMBasicCost_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void TxtEdPer_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void TxtCessPer_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void TxtSHCessPer_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void TxtTaxPer_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void TxtSlitting_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void TxtOthers_TextChanged(object sender, EventArgs e)
        {
            RMCostTotal();
        }

        private void GrdMaterial_CellChanged(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            SubTotal();
        }
        private void InnerDataDelSchedule(DataTable DT1)
        {
            try
            {
                int currentrow = GrdMaterial.Row;
                string InvNo = Convert.ToString( TxtEstimationNo.Text + "/" + TxtAccYear.Text);
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {

                        if ((DtData2.Rows[j - 1]["CostEstimationNo"].ToString() == InvNo && DtData2.Rows[j - 1]["MaterialCode"].ToString() == Convert.ToString(GrdMaterial[currentrow,1])))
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
        public void ReadPoTable1()
        {
            int currentrow1 = GrdMaterial.Row;
            InnerDataDelSchedule(DtData2);
            for (int i = 0; i < GrdMaterialSpeci.RowCount - 1; i++)
            {

                    DRow2 = DtData2.NewRow();

                    DRow2["MaterialCode"] = TxtMaterialCode.Text;
                    DRow2["MaterialName"] = TxtMaterialName.Text;
                    DRow2["CostEstimationNo"] = Convert.ToString(TxtEstimationNo.Text + "/" + TxtAccYear.Text);
                    DRow2["MaterialSpecification"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[0].Value);
                    DRow2["Parameter1"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[1].Value);
                    DRow2["Parameter2"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[2].Value);
                    DRow2["Parameter3"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[3].Value);
                    DRow2["UOM1"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[4].Value);
                    DRow2["UOM2"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[5].Value);
                    DRow2["UOM3"] = Convert.ToString(GrdMaterialSpeci.Rows[i].Cells[6].Value);
                    DRow2["Specification1"] = Convert.ToDouble(GrdMaterialSpeci.Rows[i].Cells[7].Value);
                    DRow2["Specification2"] = Convert.ToDouble(GrdMaterialSpeci.Rows[i].Cells[8].Value);
                    DRow2["Specification3"] = Convert.ToDouble(GrdMaterialSpeci.Rows[i].Cells[9].Value);
                    DRow2["UserId"] = SWOT_MFG.MdlAuto.StrUserName;
                    DRow2["EntryDatetime"] = SW.SWDateNow();
                    DRow2["SINo"] = Convert.ToInt32(i + 1);
                    //DRow["UserId"] = Convert.ToString(GrdMaterialSpeci[i + 1, 9]);
                    //DRow["EntryDatetime"] = SW.SWDateNow();
                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
            }

        }

        private void BtnMatOk_Click(object sender, EventArgs e)
        {
            InnerDataDelSchedule(DtData2);
            ReadPoTable1();
            Visibletrue();
            GRPBox1.Visible = true;
            groupBox1.Visible = true;
            
        }

        private void TxtSCustomerName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Customers");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
            FrmV.Show(this);
        }

        private void TxtSCustomerName_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Customers");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtSCustomerName_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Customers");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CostEstimation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
                e.Handled = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void Emt()
        {
            if (TxtSCostEstimationNo.Text == "Press F1 For Choose")
            {
                TxtSCostEstimationNo.Text = "";
            }
            if (TxtSCustomerName.Text == "Press F1 For Choose")
            {
                TxtSCustomerName.Text = "";
            }
        }

        private void sShow()
        {
            if (TxtSCostEstimationNo.Text == "")
            {
                TxtSCostEstimationNo.ForeColor = Color.Gray;
                TxtSCostEstimationNo.Text = "Press F1 For Choose";
                this.TxtSCostEstimationNo.Leave += new System.EventHandler(this.TxtSCostEstimationNo_Leave);
                this.TxtSCostEstimationNo.Enter += new System.EventHandler(this.TxtSCostEstimationNo_Enter);
            }
            if (TxtSCustomerName.Text == "")
            {
                TxtSCustomerName.ForeColor = Color.Gray;
                TxtSCustomerName.Text = "Press F1 For Choose";
                this.TxtSCustomerName.Leave += new System.EventHandler(this.TxtSCustomerName_Leave);
                this.TxtSCustomerName.Enter += new System.EventHandler(this.TxtSCustomerName_Enter);
            }
        }
        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();
            GrdSCostEst.Rows.Count = 1;
            if (Event == "Process")
            {
                Filldt = BL.CostEstSelect("FillGrid1", TxtSCostEstimationNo.Text, TxtFrom.Text, TxtTo.Text, TxtsCustomerCode.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
            }
            //else
            //{
            //    Filldt = BL.CostEstSelect("Fill", "", "", "", "","", "");
            //}
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    GrdSCostEst.Rows.Add();
                    GrdSCostEst[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    GrdSCostEst[i + 1, 1] = Filldt.Rows[i]["CostEstimationNo"].ToString();
                    GrdSCostEst[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["CostEstimationDate"]).ToString("dd/MM/yyyy");
                    GrdSCostEst[i + 1, 3] = Filldt.Rows[i]["CustomerCode"].ToString();
                    GrdSCostEst[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());

                }
                SW.SWRowHeaderNocomp(GrdSCostEst);

            }
        }
        //private void FillGrid()
        //{
        //    DataTable Filldt = new DataTable();
        //    GrdSCostEst.Rows.Count = 1;
        //    Filldt = BL.CostEstSelect("Fill", "", "", "", "", "", "");
        //    if (Filldt.Rows.Count > 0)
        //    {
        //        for (int i = 0; i < Filldt.Rows.Count; i++)
        //        {
        //            GrdSCostEst.Rows.Add();
        //            GrdSCostEst[i + 1, 1] = Filldt.Rows[i]["CostEstimationNo"].ToString();
        //            GrdSCostEst[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["CostEstimationDate"]).ToString("dd/MM/yyyy");
        //            GrdSCostEst[i + 1, 3] = Filldt.Rows[i]["CustomerCode"].ToString();
        //            GrdSCostEst[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
        //        }
        //        SW.SWRowHeaderNocomp(GrdSCostEst);
        //    }

        //}

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            TxtSCostEstimationNo.Clear();
            FillGrid();
            TxtSCustomerName.Focus();
            filter();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
        }

        private void TxtSCustomerName_Enter(object sender, EventArgs e)
        {
            if (TxtSCustomerName.Text == "Press F1 For Choose")
            {
                TxtSCustomerName.Text = "";
                TxtSCustomerName.ForeColor = Color.Gray;
            }
        }

        private void TxtSCustomerName_Leave(object sender, EventArgs e)
        {
            if (TxtSCustomerName.Text.Length == 0)
            {
                TxtSCustomerName.Text = "Press F1 For Choose";
                TxtSCustomerName.ForeColor = Color.Gray;

            }
        }
        private void filter()
        {
            TxtSCostEstimationNo.ForeColor = Color.Gray;
            TxtSCostEstimationNo.Text = "Press F1 For Choose";
            this.TxtSCostEstimationNo.Leave += new System.EventHandler(this.TxtSCostEstimationNo_Leave);
            this.TxtSCostEstimationNo.Enter += new System.EventHandler(this.TxtSCostEstimationNo_Enter);
            TxtSCustomerName.ForeColor = Color.Gray;
            TxtSCustomerName.Text = "Press F1 For Choose";
            this.TxtSCustomerName.Leave += new System.EventHandler(this.TxtSCustomerName_Leave);
            this.TxtSCustomerName.Enter += new System.EventHandler(this.TxtSCustomerName_Enter);
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();
            }
        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid();

            }
        }

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid();
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GrdSCostEst.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);

                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage && TotalPage>0)
                    {
                        MessageBox.Show(" Maximum pages are " + TotalPage + "");
                        if (this.TotalPage > 0)
                        {
                            this.CurrentPageIndex = 1;
                            TxtPageNo.Text = CurrentPageIndex.ToString();
                        }
                    }

                }
                else
                {
                    TxtPageNo.Clear();
                    TxtPageNo.Focus();
                }
            }
        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GrdSCostEst.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }

        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GrdSCostEst.Rows.Count > 1)
            {

                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid();
                    }
                }
                else
                {
                    MessageBox.Show("Page Number Should Not be Empty");
                }

            }
        }
        private void CalculateTotalPages(int PageSize)
        {
            PageDt = BL.CostEstSelect("FillGrid1", "", "", "", "", "", "");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }
            FillGrid();
            TxtPageNo_Validated("", e);
            TxtSCustomerName.Focus();
            TxtPageNo.Text = "1";
            filter();
            TxtSCostEstimationNo.Clear();
        }

        private void DTP3_Validated(object sender, EventArgs e)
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

        private void DTP3_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtFrom.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
            }
        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP3.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }
        }

        private void GrdSCostEst_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                for (int i = 0; i < GrdSCostEst.Rows.Count - 1; i++)
                {
                    int Selectedrow = GrdSCostEst.Row;
                    if (Selectedrow >= 1)
                    {
                        if (Convert.ToString(GrdSCostEst[Selectedrow, 1]) != "")
                        {
                            if (GrdSCostEst.ColSel == 5)
                            {
                               // FrmCostEstimation_Activated("", e);
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(GrdSCostEst[Selectedrow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEstimationNo.Text = sps[0];
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(GrdSCostEst[Selectedrow, 1]));
                                DisplayDtTable(Convert.ToString(GrdSCostEst[Selectedrow, 1]));
                                DisplayInner(Convert.ToString(GrdSCostEst[Selectedrow, 1]));
                                DisplayDtTable1(Convert.ToString(GrdSCostEst[Selectedrow, 1]));
                                DisplayRmCostInner(Convert.ToString(GrdSCostEst[Selectedrow, 1]));
                                SW.SWFormButtonStatus(this, "Update");
                                TbCtrlCostEstimation.SelectedTab = Add;
                                TxtEstimationNo.Focus();
                            }
                            else if (GrdSCostEst.ColSel == 6)
                            {
                               // FrmCostEstimation_Activated("", e);
                                if (MdlAuto.StrDelete == "0")
                                {
                                    MessageBox.Show("Delete not allowed", CompanyName);
                                    return;
                                }

                                if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    String StrDeleteErrorResult;
                                    DataTable DeleteDtData = new DataTable();
                                    DeleteDtData = BL.CostEstSelect("Delete", Convert.ToString(GrdSCostEst[Selectedrow, 1]),"","","","","");
                                    StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                    if (StrDeleteErrorResult == "547")
                                    {
                                        MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                    }
                                    else if (StrDeleteErrorResult == "No Error")
                                    {
                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        TxtEstimationNo.Clear();
                                        FillGrid();
                                        GrdSCostEst.Rows.Count = 1;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        TxtEnquiryNo.Focus();
                                        SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                        DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                        filter();
                                        GrdSCostEst.Rows.Count = 2;
                                        if (GrdSCostEst.Rows.Count > 1)
                                        {
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = false;
                                        }
                                        else
                                        {
                                            TxtPageNo.Text = "1";
                                            TxtPageNo.ReadOnly = true;

                                        }
                                        GrdSCostEst.Col = 1;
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
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emt();
            SFill("Process");
            sShow();
        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtFrom, e);
        }

        private void TxtTo_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtTo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.CheckDateKeypress(TxtTo, e);
        }

        private void TxtTo_Leave(object sender, EventArgs e)
        {
            if (TxtTo.Text != "")
            {
                if (SW.ValidateLeafYear(TxtTo) == false)
                {
                    SW.CheckDate(TxtFrom, TxtTo);
                }

                else
                {
                    MessageBox.Show("Invalidate Date");
                    TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                }
            }
        }

    }
}
