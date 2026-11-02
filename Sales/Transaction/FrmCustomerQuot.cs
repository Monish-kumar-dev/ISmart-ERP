using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.IO;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;

namespace SWOT_MFG
{
    public partial class FrmCustomerQuot : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();

        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();

        DataTable PageDt = new DataTable();
        DataTable DtData = new DataTable();
        String StrAction, ErrorResult;
        int _intIncNo, _RevIncNo;
        SaveFileDialog sfd = new SaveFileDialog();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        String TmpInc, TmprevInc;
        string FileExtension = "";
        String AFlag = "";
        String UplodeFile = "";
        String EmployeeCode = "";
        String EmployeeName = "";
        private static string CostEstimationNo, RefQuotNo = "";
        String LState = "", VState = "";
        DataTable DtAllocateUpload = new DataTable();
        DataTable DtDataUpload = new DataTable();
        DataTable DtAllocateSpec = new DataTable();
        DataTable DtDataSpec = new DataTable();
        String data = "0";

        public FrmCustomerQuot(string QuotationNo = "", string EnquiryNOQ = "", string locationCodeQ = "", string EnqDateQ = "", string CustomerCodeQ = "",
            string CustEnquiryNoQ = "", string ETypeQ = "", string CustomerNotifiQuotNo = "",string ApprovalReverse="")
        {
            InitializeComponent();
            lblApprovalStatus.Visible = false;
            cmbApprovalStatus.Visible = false;
            
            //TxtPreparedby.Text = MdlAuto.StrUserName;
            new FormBorderizer(this.Controls);
            SW.SWFormColor(this);
            // SW.SWLabelColor(this);
            SW.SetFunctionalrights("Marketing", "Customer Quotation");
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            label46.Visible = false;
            CmpApprovedStatus.Visible = false;

            DtDataUpload.Columns.Add(new DataColumn("QuotationNo", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("Path", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("DrawingRevisionNo", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("CreatedDate", typeof(String)));
            DtDataUpload.Columns.Add(new DataColumn("DrawingOwner", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("DrawingBy", typeof(string)));
            DtDataUpload.Columns.Add(new DataColumn("SINo", typeof(int)));

            DtDataSpec.Columns.Add(new DataColumn("QuotationNo", typeof(string)));
            DtDataSpec.Columns.Add(new DataColumn("PartCode", typeof(string)));
            DtDataSpec.Columns.Add(new DataColumn("Category", typeof(string)));
            DtDataSpec.Columns.Add(new DataColumn("CategoryType", typeof(string)));
            DtDataSpec.Columns.Add(new DataColumn("Specification", typeof(string)));
            DtDataSpec.Columns.Add(new DataColumn("EnquirySpecification", typeof(string)));
            DtDataSpec.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtDataSpec.Columns.Add(new DataColumn("RowNo", typeof(int)));
            TxtApprovedBy.Visible = false;
            if (!String.IsNullOrEmpty(QuotationNo))
            {
                button2.Visible = true;
                lblModifiedReason.Visible = true;
                TxtmodifiedReason.Visible = true;
                string sp = (Convert.ToString(QuotationNo));
                
                String SLocCode = SW.SWGet_Name("LocationCode", "Tbl_QuotationHd", "QuotationNo", sp);
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                TxtAccYear.Text = sps[1];
                TxtApprovedBy.Visible = true;
                label45.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                SW.SetFunctionalrights("Marketing", "Customer Quotation");
                BtnSubmit.Text = "&Approve";
                StrAction = "Approve";
                DisplayHeaderTable(QuotationNo);
                DisplayDtTable(QuotationNo,"");
                DisplayDtAdditionalTable(QuotationNo);
                DisplayDtTermsTable(QuotationNo);
                DisplayDtUploadTable(QuotationNo);
                DisplayDtTestingTable(QuotationNo);
                DisplayDtCertificateTable(QuotationNo);
                DisplaySpecificationTable(QuotationNo);
                DisplayDocTable(QuotationNo);
                FlexGrdSupQuot.AllowEditing = false;
                TxtEnqNo.Enabled = false;
                TxtLocationCode.Enabled = false;
                TxtKindAttn.Enabled = false;
                TxtMobile.Enabled = false;
                comboBox1.Enabled = false;
                txtCurrencyCode.Enabled = false;
                TxtRemarks.Enabled = false;
                TxtDisPer.Enabled = false;
                CalTotal();
                data = "1";
                //comboBox1.Text = SW.SWGet_Name("OrderType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                if (comboBox1.Text != "Domestic")
                {
                    label49.Visible = true;
                    label50.Visible = true;
                    label51.Visible = true;
                    txtCurrencyCode.Visible = true;
                    txtCurrencyName.Visible = true;
                    txtCurrencyValue.Visible = true;
                    groupBox5.Visible = true;
                }
                else
                {
                    label49.Visible = false;
                    label50.Visible = false;
                    label51.Visible = false;
                    txtCurrencyCode.Visible = false;
                    txtCurrencyName.Visible = false;
                    txtCurrencyValue.Visible = false;
                    groupBox5.Visible = false;
                }
                //label46.Visible = true;
                //CmpApprovedStatus.Visible = true;
                //label33.Visible = true;

                if (BtnSubmit.Text == "&Update")
                {
                    if (CmpApprovedStatus.Text == "Approved")
                    {
                        CmpApprovedStatus.BackColor = Color.Green;
                        CmpApprovedStatus.SelectedItem = false;
                    }
                    else if (CmpApprovedStatus.Text == "Not Approved")
                    {
                        CmpApprovedStatus.BackColor = Color.OrangeRed;
                    }
                    else if (CmpApprovedStatus.Text == "Pending")
                    {
                        CmpApprovedStatus.BackColor = Color.Red;
                    }
                }
                TxtmodifiedReason.Clear();
                //lblApprovalStatus.Visible = true;
                //cmbApprovalStatus.Visible = true;
               
            }

            else if (!String.IsNullOrEmpty(CustomerNotifiQuotNo))
            {
                //button2.Visible = true;
                //lblModifiedReason.Visible = true;
                //TxtmodifiedReason.Visible = true;
                string sp = (Convert.ToString(CustomerNotifiQuotNo));

                String SLocCode = SW.SWGet_Name("LocationCode", "Tbl_QuotationHd", "QuotationNo", sp);
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                TxtAccYear.Text = sps[1];
                //TxtApprovedBy.Visible = true;
                //label45.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                SW.SetFunctionalrights("Marketing", "Customer Quotation");
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                DisplayHeaderTable(CustomerNotifiQuotNo);
                DisplayDtTable(CustomerNotifiQuotNo,"");
                DisplayDtAdditionalTable(CustomerNotifiQuotNo);
                DisplayDtTermsTable(CustomerNotifiQuotNo);
                DisplayDtUploadTable(CustomerNotifiQuotNo);
                DisplayDtTestingTable(CustomerNotifiQuotNo);
                DisplayDtCertificateTable(CustomerNotifiQuotNo);
                DisplaySpecificationTable(CustomerNotifiQuotNo);
                DisplayDocTable(CustomerNotifiQuotNo);
                CalTotal();
                data = "2";
                //comboBox1.Text = SW.SWGet_Name("OrderType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                if (comboBox1.Text != "Domestic")
                {
                    label49.Visible = true;
                    label50.Visible = true;
                    label51.Visible = true;
                    txtCurrencyCode.Visible = true;
                    txtCurrencyName.Visible = true;
                    txtCurrencyValue.Visible = true;
                    groupBox5.Visible = true;
                }
                else
                {
                    label49.Visible = false;
                    label50.Visible = false;
                    label51.Visible = false;
                    txtCurrencyCode.Visible = false;
                    txtCurrencyName.Visible = false;
                    txtCurrencyValue.Visible = false;
                    groupBox5.Visible = false;
                }
                //label46.Visible = true;
                //CmpApprovedStatus.Visible = true;
                //label33.Visible = true;

            }
            else if (!String.IsNullOrEmpty(ApprovalReverse))
            {
                //button2.Visible = true;
                //lblModifiedReason.Visible = true;
                //TxtmodifiedReason.Visible = true;
                string sp = (Convert.ToString(ApprovalReverse));

                String SLocCode = SW.SWGet_Name("LocationCode", "Tbl_QuotationHd", "QuotationNo", sp);
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                TxtAccYear.Text = sps[1];
                //TxtApprovedBy.Visible = true;
                //label45.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                SW.SetFunctionalrights("Marketing", "Customer Quotation");
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                DisplayHeaderTable(ApprovalReverse);
                DisplayDtTable(ApprovalReverse,"");
                DisplayDtAdditionalTable(ApprovalReverse);
                DisplayDtTermsTable(ApprovalReverse);
                DisplayDtUploadTable(ApprovalReverse);
                DisplayDtTestingTable(ApprovalReverse);
                DisplayDtCertificateTable(ApprovalReverse);
                DisplaySpecificationTable(ApprovalReverse);
                DisplayDocTable(ApprovalReverse);
                CalTotal();
                data = "3";
                //CmpApprovedStatus.Visible = true;
                CmpApprovedStatus.Text = "Pending";
                //comboBox1.Text = SW.SWGet_Name("OrderType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                if (comboBox1.Text != "Domestic")
                {
                    label49.Visible = true;
                    label50.Visible = true;
                    label51.Visible = true;
                    txtCurrencyCode.Visible = true;
                    txtCurrencyName.Visible = true;
                    txtCurrencyValue.Visible = true;
                    groupBox5.Visible = true;
                }
                else
                {
                    label49.Visible = false;
                    label50.Visible = false;
                    label51.Visible = false;
                    txtCurrencyCode.Visible = false;
                    txtCurrencyName.Visible = false;
                    txtCurrencyValue.Visible = false;
                    groupBox5.Visible = false;
                }
                //label46.Visible = true;
                //CmpApprovedStatus.Visible = true;
                //label33.Visible = true;

            }
            else if (!String.IsNullOrEmpty(EnquiryNOQ))
            {
                data = "1";
                MdlAuto.EnqDasdBDFeasibility = 1;
                if (MdlAuto.EnqDasdBDFeasibility == 1)
                {
                    TxtEnqNo.Text = EnquiryNOQ;
                    CmbStatus.Text = "Pending";
                    TxtLocationCode.Text = locationCodeQ;
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", locationCodeQ);
                    TxtCustenqNo.Text = SW.SWGet_Name("CustEnquiryNo", "Tbl_EnquiryHD", "EnquiryNo", TxtEnqNo.Text);
                    TxtEnqDate.Text = EnqDateQ;
                    TxtCustomerCode.Text = CustomerCodeQ;
                    TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHD", "EnquiryNo", TxtEnqNo.Text);
                    CmbQuotationType.Text = ETypeQ;

                    string duedate = SW.SWGet_Name("DueDate", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                    if (duedate != "")
                    {
                        TxtDueDate.Text = Convert.ToDateTime(duedate).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtDueDate.Text = duedate;
                    }
                    CmbQuotationType.Text = SW.SWGet_Name("EType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                    CostEstimationNo = SW.SWGet_Name("CostEstimationNo", "Tbl_CostEstimationHd", "EnquiryNo", TxtEnqNo.Text);
                    if (CostEstimationNo == "")
                    {
                        DisplayWOCostEstTable(TxtEnqNo.Text);
                    }
                    FlxCertification.Rows.Count = 1;
                    DataTable dt = new DataTable();
                    dt = BL.SelectCustQuot("Certification", "", "", "", "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlxCertification.Rows.Count += 1;
                            FlxCertification[FlxCertification.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);
                        }
                        SW.SWRowHeaderNocomp(FlxCertification);
                    }
                    FlexTesting.Rows.Count = 1;
                    DataTable dtT = new DataTable();
                    dtT = BL.SelectCustQuot("Testing", "", "", "", "", "", "", "", "", "");
                    if (dtT.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtT.Rows.Count; i++)
                        {
                            FlexTesting.Rows.Count += 1;
                            FlexTesting[FlexTesting.Rows.Count - 1, 1] = Convert.ToString(dtT.Rows[i]["Description"]);
                        }
                        SW.SWRowHeaderNocomp(FlexTesting);
                    }

                    DisplayTearmsEnquiry(TxtEnqNo.Text);
                    DisplaySpecficationEnquiry(TxtEnqNo.Text);
                    DisplayUploadEnquiry(TxtEnqNo.Text);
                    LoadDocument();
                    comboBox1.Text = SW.SWGet_Name("OrderType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                    if (comboBox1.Text != "Domestic")
                    {
                        label49.Visible = true;
                        label50.Visible = true;
                        label51.Visible = true;
                        txtCurrencyCode.Visible = true;
                        txtCurrencyName.Visible = true;
                        txtCurrencyValue.Visible = true;
                        groupBox5.Visible = true;
                    }
                    else
                    {
                        label49.Visible = false;
                        label50.Visible = false;
                        label51.Visible = false;
                        txtCurrencyCode.Visible = false;
                        txtCurrencyName.Visible = false;
                        txtCurrencyValue.Visible = false;
                        groupBox5.Visible = false;
                    }

                }
                else
                {
                    MdlAuto.EnqDasdBDFeasibility = 0;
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

        //Form Load
        private void FrmSupQuot_Load(object sender, EventArgs e)
        {
            FlexGrdSupQuot.Rows[0].Height = 30;
            SW.SetFunctionalrights("Marketing", "Customer Quotation");
            DataTable MainPart = new DataTable();
            // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
            MainPart = BL.SelectAppSetup("", "Load1", 1002);
            if (MainPart.Rows.Count > 0)
            {
                cmbApprovalStatus.DataSource = MainPart;
                cmbApprovalStatus.ValueMember = "paramDtlID";
                cmbApprovalStatus.DisplayMember = "displayValue";
            }
            panel1.Visible = false;
            SW.SWRowHeaderNocomp(FlexGrdSupQuot);
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            //CmbPageSize.SelectedIndex = 0;
            //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            //FillGrid("FillGrid");
            //TxtPageNo.Text = "1";
            LblHelp.Visible = false;
            lblS3.Visible = true;
            label1.Visible = true;
            FlexGrdSupQuot.Cols[4].Editor = this.textBox1;
            FlexGrdSupQuot.Cols[6].Editor = this.textBox2;
            FlexGrdSupQuot.Cols[7].Editor = this.textBox3;
            FlexGrdSupQuot.Cols[12].Editor = this.textBox4;
            FlexGrdSupQuot.Cols[13].Editor = this.textBox5;
            FlexGrdSupQuot.Cols[15].Editor = this.textBox6;
            FlexGrdSupQuot.Cols[16].Editor = this.textBox7;
            FlexGrdSupQuot.Cols[17].Editor = this.textBox8;
            FlexGrdSupQuot.Cols[18].Editor = this.textBox9;
            FlexGrdSupQuot.Cols[19].Editor = this.textBox10;
            FlexGrdSupQuot.Cols[20].Editor = this.textBox11;
            FlexGrdSupQuot.Cols[26].Editor = this.CmpType;
            FlexSpecification.Cols[2].Editor = this.RichTextspecValue;
            //CmbQuotationType.SelectedIndex = 0;
            Digit();
            filter();
            ChkRev.Visible = false;
            TxtLocationCode.Focus();

            if (data != "1" && data != "2" && data != "3")
            {
                CmbStatus.Text = "Pending";
                CmpApprovedStatus.Text = "Pending";
                TxtPreparedby.Text = MdlAuto.StrUserName;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
            }
            //label49.Visible = false;
            //label50.Visible = false;
            //label51.Visible = false;
            //txtCurrencyCode.Visible = false;
            //txtCurrencyName.Visible = false;
            //txtCurrencyValue.Visible = false;
            //groupBox5.Visible = false;
        }


        //Form Key Press
        private void FrmSupQuot_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (e.KeyChar == 13)
            //{
            //    SW.SWFormKeyPress(this, e.KeyChar);
            //}
            //else if (e.KeyChar == 39)
            //{
            //    e.Handled = true;
            //}
            //SW.EscapeEvent(this, e);
        }

        //Change the Record
        public void ChangeRecord(String StrAction)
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
            else if (StrAction == "Approve")
            {
                Type = "Approve";
                InsertTable1(Type);

            }

        }
        public void call()
        {
            StrAction = "Approve";
            BtnSubmit.Text = "&Approve";
        }

        //Code Generation for Quotation No
        private void CodeGen()
        {
            String Approvepo1 = SW.SWGet_Name("EQNoSame", "Tbl_SalesSettingScreen", "EQNoSame", "Yes");
            if (Approvepo1 == "Yes")
            {
                if (TxtEnqNo.Text != "") 
                {
                    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                    String SwA = TxtEnqNo.Text.Replace("/" + TxtAccYear.Text, "");
                    String SWA1 = SwA.Replace(TxtLocationCode.Text, "");
                    if (SWA1 == "")
                    {
                        SWA1 = "0";
                    }
                    if (Convert.ToDouble(SWA1) > 499)
                    {

                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                        //TxtQuotNo.Text = TmpInc + "/" + TxtAccYear.Text;
                        TxtQuotDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        String S = TxtEnqNo.Text.Replace("/" + TxtAccYear.Text, "");
                        String S1 = S.Replace(TxtLocationCode.Text, "");
                        TxtQuotNo.Text = S1;
                        TxtIncMat.Text = S1;
                    }
                    else
                    {
                        DataTable Dt = new DataTable();
                        Dt = BL.SelectCustQuot("CodeGen", "", "", "", "", "", "499", "", "", MdlAuto.StrAccYear);
                        String m = Dt.Rows[0]["incno"].ToString();
                        if (m == "")
                        {
                            m = "0";
                        }
                        _intIncNo = Convert.ToInt32(m);
                        //SW.SWGetMaxCode("Tbl_QuotationHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                        TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                        TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                        //TxtQuotNo.Text = TmpInc + "/" + TxtAccYear.Text;
                        TxtQuotNo.Text = TmpInc;
                        TxtQuotDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                        TxtIncMat.Text = TmpInc;
                    }
                }
            }
            else
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_QuotationHd", "IncNo", "", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "");
                TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                //TxtQuotNo.Text = TmpInc + "/" + TxtAccYear.Text;
                TxtQuotNo.Text = TmpInc;
                TxtQuotDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtIncMat.Text = TmpInc;

            }
        
        
        }

        private void RevGen()
        {
           // _RevIncNo = SW.SWGetMaxCode("Tbl_QuotationHd", "RevIncNo", "QuotationNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text);
           // TmprevInc = Convert.ToString(string.Format("{0:D5}", _RevIncNo));
           // TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
           // TxtRevisionNo.Text = Convert.ToString(_RevIncNo);
           // TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
           // TxtRevInc.Text = TmprevInc;
           //// TxtQuotNo.Text = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
           // //TxtQuotNo.Text = "REV" + TmprevInc + "/" + TxtAccYear.Text;
        }
        private void InsertTable1(string FlagType)
        {
            String Approval = SW.SWGet_Name("DocNo", "ViwApprovalCount", "DocNo", "1120");
            if (Approval != "")
            {
                if (StrAction == "Save")
                {
                    CodeGen();
                }

                DataTable DtInsert1 = new DataTable();
                DataTable DtData1 = new DataTable();
                DataTable DtAllocate1 = new DataTable();
                string com1 = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;

                DataRow DRow1 = null;
                DtData1.Columns.Add(new DataColumn("docType", typeof(string)));
                DtData1.Columns.Add(new DataColumn("docNo", typeof(string)));
                DtData1.Columns.Add(new DataColumn("docValue", typeof(string)));
                DtData1.Columns.Add(new DataColumn("reqDateTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("remarks", typeof(string)));
                DtData1.Columns.Add(new DataColumn("isApproved", typeof(string)));
                DtData1.Columns.Add(new DataColumn("apprDateTime", typeof(string)));
                DtData1.Columns.Add(new DataColumn("markAsNextLevelApproval", typeof(string)));
                DtData1.Columns.Add(new DataColumn("ID", typeof(int)));
                DtData1.Columns.Add(new DataColumn("CC", typeof(string)));
                DtData1.Columns.Add(new DataColumn("C011_ID", typeof(int)));
                DtData1.Columns.Add(new DataColumn("ModifiedReason", typeof(string)));
                // FlexGridPurIndNote.Rows.Count = 1;
                //for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                //{
                String ChkApproved;
                if (cmbApprovalStatus.SelectedValue.ToString() == "1202")
                {
                    ChkApproved = "Y";
                }
                else
                {
                    ChkApproved = "N";
                }
                if (cmbApprovalStatus.SelectedValue.ToString() == "1203")
                {
                    ChkApproved = "R";
                }
                if (cmbApprovalStatus.SelectedValue.ToString() == "1204")
                {
                    ChkApproved = "M";
                }
                DRow1 = DtData1.NewRow();
                DRow1["docType"] = "1120";
                DRow1["docNo"] = com1.ToString();
                DRow1["docValue"] = TxtTotal.Text;
                DRow1["reqDateTime"] = "";
                DRow1["remarks"] = "";
                DRow1["isApproved"] = ChkApproved;
                DRow1["apprDateTime"] = "";
                DRow1["markAsNextLevelApproval"] = "";
                DRow1["ModifiedReason"] = TxtmodifiedReason.Text;
                string apprNotificationIDVal = SW.SWGet_NameFour("ID", "ApporvalNotifications", "docNo", com1.ToString(), "isApproved", "N", "apprEmpID", MdlAuto.StrLoginEmployeeCode, "docType", "1120");
                DRow1["ID"] = apprNotificationIDVal;
                DRow1["CC"] = "";
                // 1102 - as Supplier PO in C011 Param Details Table
                DRow1["C011_ID"] = "1120";
                DtData1.Rows.Add(DRow1);
                DtAllocate1 = DtData1;
                // }
                DtInsert1 = BL.DocApproval(DtAllocate1, FlagType, MdlAuto.StrLoginEmployeeCode);
                ErrorResult = BL.checkErrorinDatatable(DtInsert1);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Customer Quotation" + " " + com1 + " " + "" + DtInsert1.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.Close();
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectDOC(s);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                        PurchaseNew1.Show();
                        PurchaseNew1.BringToFront();
                        //frmMain_Load("", new EventArgs());
                    }
                    DtData.Rows.Clear();
                    FlexGrdSupQuot.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Marketing", "Customer Quotation");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("FillGrid");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    FlexGrdSupQuot.Rows.Count = 2;
                    FlexAdditionalCharges.Rows.Count = 1;
                    FlexAdditionalCharges.Rows.Count = 2;
                    FlxTerms.Rows.Count = 1;
                    FlxTerms.Rows.Count = 2;
                    C1FlexDocument.Rows.Count = 1;
                    C1FlexDocument.Rows.Count = 2;
                    FlexUpload.Rows.Count = 1;
                    FlexUpload.Rows.Count = 2;
                    FlxCertification.Rows.Count = 1;
                    FlxCertification.Rows.Count = 2;
                    FlexTesting.Rows.Count = 1;
                    FlexTesting.Rows.Count = 2;
                    CmbStatus.Text = "Pending";
                    filter();
                    Digit();
                    ChkRev.Visible = false;
                    CmbQuotationType.SelectedIndex = 0;
                    TxtLocationCode.Focus();
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
                if (data == "1")
                {
                    this.Close();
                    DataSet DS = new DataSet();
                    string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                    DS = BL.SelectDOC(s);
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                        PurchaseNew1.Show();
                        PurchaseNew1.BringToFront();                        
                    }
                }
            }
            else
            {
                StrAction = "Update";
                DataTable MainPart = new DataTable();
                // 1002 is C011_ParamDetails - C010_ParamId - Approval Status
                MainPart = BL.SelectAppSetup("", "Load2", 1002);
                if (MainPart.Rows.Count > 0)
                {
                    cmbApprovalStatus.DataSource = MainPart;
                    cmbApprovalStatus.ValueMember = "paramDtlID";
                    cmbApprovalStatus.DisplayMember = "displayValue";
                }
                if (AFlag == "M")
                {
                    CmpApprovedStatus.Text = " ";
                }
                else
                {
                    CmpApprovedStatus.Text = "Approved";
                }
                ChkRev.Checked = false;
                InsertTable(StrAction);
      
            
            }
        }

        //Insert data to Table
        private void InsertTable(string FlagType)
        {
            try
            {

                if (StrAction == "Save")
                {
                    CodeGen();
                }
                DataTable DtInsert = new DataTable();
                DataTable DtAllocate = new DataTable();
                DataTable DtData = new DataTable();

                DataTable DtAllocateAdditional = new DataTable();
                DataTable DtDataAdditional = new DataTable();

                DataTable DtAllocateTerms = new DataTable();
                DataTable DtDataTerms = new DataTable();

                DataTable DtAllocateDoc = new DataTable();
                DataTable DtDataDoc = new DataTable();



                DataTable DtAllocateCertificate= new DataTable();
                DataTable DtDataCertificate = new DataTable();

                DataTable DtAllocateTesting = new DataTable();
                DataTable DtDataTesting = new DataTable();

                String com = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
               /* if (StrAction == "Update")
                {
                    if (BtnSubmit.Text == "&Update")
                    {
                        if (ChkRev.Checked == true)
                        {
                            if (CmpApprovedStatus.Text == "Approved")
                            {

                                RevGen();
                            }
                        }
                        else
                        {
                            com = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
                        }
                    }
                }*/
                
                DataRow DRow = null;
                //DtData.Columns.Add(new DataColumn("QuotationNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("CostEstimationNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
                DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
                DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
                DtData.Columns.Add(new DataColumn("OtherCost", typeof(double)));
                DtData.Columns.Add(new DataColumn("TaxPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("CGSTPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("SGSTPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("SGSTAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("IGSTPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("IGSTAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("UTGSTPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("UTGSTAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("Packing", typeof(double)));
                DtData.Columns.Add(new DataColumn("PackingAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("Forwarding", typeof(double)));
                DtData.Columns.Add(new DataColumn("ForwardingAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("TotalAmount", typeof(double)));
                DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtData.Columns.Add(new DataColumn("Category", typeof(string)));
                DtData.Columns.Add(new DataColumn("CategoryType", typeof(string)));
                DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtData.Columns.Add(new DataColumn("DiscountPer", typeof(double)));
                DtData.Columns.Add(new DataColumn("DiscountAmount", typeof(double)));
                //DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(string)));

                for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
                {
                    DRow = DtData.NewRow();
                    //FlexGrdSupQuot[i + 1, 19] = Convert.ToString(com);
                  //  DRow["QuotationNo"] = FlexGrdSupQuot[i + 1, 19];
                    DRow["CostEstimationNo"] = Convert.ToString(FlexGrdSupQuot[i + 1, 1]);
                    DRow["PartNo"] = Convert.ToString(FlexGrdSupQuot[i + 1, 2]);
                    DRow["PartName"] = Convert.ToString(FlexGrdSupQuot[i + 1, 3]);
                    DRow["Qty"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 4]);
                    DRow["UOM"] = Convert.ToString(FlexGrdSupQuot[i + 1, 5]);
                    DRow["Rate"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 6]);
                    DRow["Amount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 7]);
                    DRow["DiscountPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
                    DRow["DiscountAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 9]);
                    DRow["OtherCost"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 10]);
                    DRow["TaxPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 11]);
                    DRow["CGSTPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 12]);
                    DRow["CGSTAmount"] = Convert.ToString(FlexGrdSupQuot[i + 1, 13]);
                    DRow["SGSTPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 14]);
                    DRow["SGSTAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 15]);
                    DRow["IGSTPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 16]);
                    DRow["IGSTAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 17]);
                    DRow["UTGSTPer"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 18]);
                    DRow["UTGSTAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 19]);
                    DRow["Packing"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 20]);
                    DRow["PackingAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 21]);
                    DRow["Forwarding"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 22]);
                    DRow["ForwardingAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 23]);
                    DRow["TotalAmount"] = Convert.ToDouble(FlexGrdSupQuot[i + 1, 24]);
                    DRow["Category"] = Convert.ToString(FlexGrdSupQuot[i + 1, 25]);
                    DRow["CategoryType"] = Convert.ToString(FlexGrdSupQuot[i + 1, 26]);
                    DRow["Remarks"] = Convert.ToString(FlexGrdSupQuot[i + 1, 29]);
                    DRow["SINO"] = Convert.ToInt32(i + 1);
                    //DRow["EntryDatetime"] = SW.SWDateNow();

                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;

                }


                DataRow DRowAdditional = null;
                DtDataAdditional.Columns.Add(new DataColumn("PartNo", typeof(string)));
                DtDataAdditional.Columns.Add(new DataColumn("Qty", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("UOM", typeof(string)));
                DtDataAdditional.Columns.Add(new DataColumn("Rate", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("Amount", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("TaxPer", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("CGSTPer", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
                DtDataAdditional.Columns.Add(new DataColumn("SGSTPer", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("SGSTAmount", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("IGSTPer", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("IGSTAmount", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("TotalAmount", typeof(double)));
                DtDataAdditional.Columns.Add(new DataColumn("Remarks", typeof(string)));
                DtDataAdditional.Columns.Add(new DataColumn("SINo", typeof(int)));
                DtDataAdditional.Columns.Add(new DataColumn("UserId", typeof(string)));
                
                for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
                {
                    DRowAdditional = DtDataAdditional.NewRow();
                    DRowAdditional["PartNo"] = Convert.ToString(FlexAdditionalCharges[i + 1, 2]);
                    DRowAdditional["Qty"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 4]);
                    DRowAdditional["UOM"] = Convert.ToString(FlexAdditionalCharges[i + 1, 5]);
                    DRowAdditional["Rate"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 6]);
                    DRowAdditional["Amount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 7]);
                    DRowAdditional["TaxPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                    DRowAdditional["CGSTPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 10]);
                    DRowAdditional["CGSTAmount"] = Convert.ToString(FlexAdditionalCharges[i + 1, 11]);
                    DRowAdditional["SGSTPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 12]);
                    DRowAdditional["SGSTAmount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 13]);
                    DRowAdditional["IGSTPer"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 14]);
                    DRowAdditional["IGSTAmount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 15]);
                    DRowAdditional["TotalAmount"] = Convert.ToDouble(FlexAdditionalCharges[i + 1, 18]);
                    DRowAdditional["Remarks"] = Convert.ToString(FlexAdditionalCharges[i + 1, 19]);
                    DRowAdditional["SINO"] = Convert.ToInt32(i + 1);
                    DRowAdditional["UserId"] = Convert.ToString(FlexAdditionalCharges[i + 1, 21]);
                    DtDataAdditional.Rows.Add(DRowAdditional);
                    DtAllocateAdditional = DtDataAdditional;

                }

                DataRow DRowTerms = null;
                DtDataTerms.Columns.Add(new DataColumn("TermsDetails", typeof(string)));
                DtDataTerms.Columns.Add(new DataColumn("SINo", typeof(int)));
                for (int i = 0; i < FlxTerms.Rows.Count - 1; i++)
                {
                    DRowTerms = DtDataTerms.NewRow();
                    DRowTerms["TermsDetails"] = Convert.ToString(FlxTerms[i + 1, 2]);
                    DRowTerms["SINo"] = Convert.ToInt32(i + 1);
                    DtDataTerms.Rows.Add(DRowTerms);
                    DtAllocateTerms = DtDataTerms;
                }

                DataRow DRowCertificate = null;
                DtDataCertificate.Columns.Add(new DataColumn("Description", typeof(string)));
                DtDataCertificate.Columns.Add(new DataColumn("Applicable", typeof(int)));
                DtDataCertificate.Columns.Add(new DataColumn("InspectionBy", typeof(string)));
                DtDataCertificate.Columns.Add(new DataColumn("PaidBy", typeof(string)));
                DtDataCertificate.Columns.Add(new DataColumn("Charges", typeof(string)));
                DtDataCertificate.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < FlxCertification.Rows.Count - 1; i++)
                {
                    if (Convert.ToInt32(FlxCertification[i + 1, 2]) == 1)
                    {
                        DRowCertificate = DtDataCertificate.NewRow();
                        DRowCertificate["Description"] = Convert.ToString(FlxCertification[i + 1, 1]);
                        DRowCertificate["Applicable"] = Convert.ToInt32(FlxCertification[i + 1, 2]);
                        DRowCertificate["InspectionBy"] = Convert.ToString(FlxCertification[i + 1, 3]);
                        DRowCertificate["PaidBy"] = Convert.ToString(FlxCertification[i + 1, 4]);
                        DRowCertificate["Charges"] = Convert.ToString(FlxCertification[i + 1, 5]);
                        DRowCertificate["SlNo"] = Convert.ToInt32(i + 1);
                        DtDataCertificate.Rows.Add(DRowCertificate);
                        DtAllocateCertificate = DtDataCertificate;
                    }
                }

                DataRow DRowTesting = null;
                DtDataTesting.Columns.Add(new DataColumn("Description", typeof(string)));
                DtDataTesting.Columns.Add(new DataColumn("Applicable", typeof(int)));
                DtDataTesting.Columns.Add(new DataColumn("InspectionBy", typeof(string)));
                DtDataTesting.Columns.Add(new DataColumn("PaidBy", typeof(string)));
                DtDataTesting.Columns.Add(new DataColumn("Charges", typeof(string)));
                DtDataTesting.Columns.Add(new DataColumn("Value", typeof(string)));
                DtDataTesting.Columns.Add(new DataColumn("SlNo", typeof(int)));
                for (int i = 0; i < FlexTesting.Rows.Count - 1; i++)
                {
                    if (Convert.ToInt32(FlexTesting[i + 1, 2]) == 1)
                    {
                        DRowTesting = DtDataTesting.NewRow();
                        DRowTesting["Description"] = Convert.ToString(FlexTesting[i + 1, 1]);
                        DRowTesting["Applicable"] = Convert.ToInt32(FlexTesting[i + 1, 2]);
                        DRowTesting["InspectionBy"] = Convert.ToString(FlexTesting[i + 1, 3]);
                        DRowTesting["PaidBy"] = Convert.ToString(FlexTesting[i + 1, 4]);
                        DRowTesting["Charges"] = Convert.ToString(FlexTesting[i + 1, 5]);
                        DRowTesting["Value"] = Convert.ToString(FlexTesting[i + 1, 6]);
                        DRowTesting["SlNo"] = Convert.ToInt32(i + 1);
                        DtDataTesting.Rows.Add(DRowTesting);
                        DtAllocateTesting = DtDataTesting;
                    }
                }


                DataRow DRowDoc = null;
                DtDataDoc.Columns.Add(new DataColumn("Document", typeof(string)));
                DtDataDoc.Columns.Add(new DataColumn("Applicable", typeof(int)));
                DtDataDoc.Columns.Add(new DataColumn("SINo", typeof(int)));
                for (int i = 0; i < C1FlexDocument.Rows.Count - 1; i++)
                {
                    if (Convert.ToInt32(C1FlexDocument[i + 1, 2]) == 1)
                    {
                        DRowDoc = DtDataDoc.NewRow();
                        DRowDoc["Document"] = Convert.ToString(C1FlexDocument[i + 1, 1]);
                        DRowDoc["Applicable"] = Convert.ToInt32(C1FlexDocument[i + 1, 2]);
                        DRowDoc["SINo"] = Convert.ToInt32(i + 1);
                        DtDataDoc.Rows.Add(DRowDoc);
                        DtAllocateDoc = DtDataDoc;
                    }
                }

     
                String Schkrevision = Convert.ToString(ChkRev);
                String Chkrevision;
                if (ChkRev.Checked == true)
                {
                    Chkrevision = "1";
                    //TxtRevQuotNo.Text = RefQuotNo + "-R" + TxtRevInc.Text;
                }
                else
                {
                   // TxtRevQuotNo.Text = com.ToString();
                    Chkrevision = "0";
                }
                DtAllocateSpec = DtDataSpec;
                DtAllocateUpload = DtDataUpload;
                DtInsert = BL.CusQuotHdinsert(TxtLocationCode.Text, TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text, TxtAccYear.Text, TxtQuotDate.Text, TxtIncMat.Text,
                TxtEnqNo.Text, TxtCustomerCode.Text, CmbQuotationType.Text, TxtKindAttn.Text, TxtPackAmt.Text,
                TxtTotTaxAmt.Text, TxtDelivery.Text, TxtInsurance.Text,
                TxtPayment.Text, TxtTotal.Text, SWOT_MFG.MdlAuto.StrUserName,
                (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                FlagType, DtAllocate, TxtSubTotal.Text, TxtRevisionNo.Text, TxtRevisionDate.Text, TxtRevQuotNo.Text, TxtRevInc.Text, Chkrevision,TxtCGST.Text, TxtSGST.Text,
                TxtIGST.Text, TxtUTGST.Text, TxtRemarks.Text, TxtDisPer.Text, TxtDisAmt.Text,
                TxtTax.Text, txtpamnt.Text, txtdelry.Text, txttrans.Text, txtvalidity.Text, txtrte1.Text, txtrte2.Text, txtrte3.Text, 
                txtrte4.Text, txtrte5.Text, DtAllocateAdditional, DtAllocateTerms, DtAllocateUpload, TxtDueDate.Text, DtAllocateCertificate,
                DtAllocateTesting, CmbStatus.Text, TxtReason.Text, TxtAdditionalCharges.Text, DtAllocateSpec, CmpApprovedStatus.Text, TxtApprovedBy.Text, DtAllocateDoc, TxtMobile.Text,
                comboBox1.Text, txtCurrencyCode.Text, txtCurrencyName.Text, txtCurrencyValue.Text, TxtmodifiedReason.Text);



                //Error Status
                ErrorResult = BL.checkErrorinDatatable(DtInsert);
                if (ErrorResult == "No Error" || ErrorResult == "No Records")
                {
                    MessageBox.Show("Quotation No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (data != "1" && data != "2" && data != "3")
                    {
                        if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            string strFormula = "({Tbl_QuotationHd.QuotationNo} = '" + com.ToString() + "')";
                            FrmRptView frmrep1 = new FrmRptView("Reports\\CustomerQuotation.rpt", strFormula, "all", "", "", 0, "");
                            frmrep1.Show();
                            //FrmRptView frmrep2 = new FrmRptView("Reports\\CustomerQuotationAnnexure.rpt", strFormula, "all", "", "", 0, "");
                            //frmrep2.Show();

                        }
                    }
                    DtData.Rows.Clear();
                    DtDataTerms.Rows.Clear();
                    DtDataAdditional.Rows.Clear();
                    DtDataSpec.Rows.Clear();
                    DtDataTesting.Rows.Clear();
                    DtDataDoc.Rows.Clear();
                    DtDataUpload.Rows.Clear();
                    DtDataCertificate.Rows.Clear();
                    FlexGrdSupQuot.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Marketing", "Customer Quotation");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("FillGrid");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    FlexGrdSupQuot.Rows.Count = 2;

                    FlexAdditionalCharges.Rows.Count = 1;
                    FlexAdditionalCharges.Rows.Count = 2;
                    FlxTerms.Rows.Count = 1;
                    FlxTerms.Rows.Count = 2;
                    C1FlexDocument.Rows.Count = 1;
                    C1FlexDocument.Rows.Count = 2;
                    FlexUpload.Rows.Count = 1;
                    FlexUpload.Rows.Count = 2;

                    FlxCertification.Rows.Count = 1;
                    FlxCertification.Rows.Count = 2;
                    FlexTesting.Rows.Count = 1;
                    FlexTesting.Rows.Count = 2;
                    CmbStatus.Text = "Pending";

                    filter();
                    Digit();
                    ChkRev.Visible = false;
                    CmbQuotationType.SelectedIndex = 0;
                    TxtLocationCode.Focus();
                    if (data == "1")
                    {
                        this.Close();
                        DataSet DS = new DataSet();
                        string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        DS = BL.SelectDOC(s);
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            FrmDocTypeRpt PurchaseNew1 = new FrmDocTypeRpt();
                            PurchaseNew1.Show();
                            PurchaseNew1.BringToFront();
                        }
                    }
                    if (data == "3")
                    {
                        this.Close();
                        string s = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "EmployeeCode", MdlAuto.StrLoginEmployeeCode);
                        DataTable DT = BL.SelectApprovalReverse("FillApprovalReverse", s);
                        if (DT.Rows.Count > 0)
                        {
                            ApprovalReverseProcess PurchaseNew1 = new ApprovalReverseProcess();
                            PurchaseNew1.Show();
                            PurchaseNew1.BringToFront();
                        }            
                    }

                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Delete data from Table
        private void DeleteTable()
        {
            try
            {
                string QuotationNo = TxtQuotNo.Text + '/' + TxtAccYear.Text;
                DataTable DT = BL.SelectSupQuot("Delete", QuotationNo, "", "", "", "", "", "", "");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Call Search
        public void Callsearch(string _strOpt)
        {
            try
            {
               
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch", "LocationMaster", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "GSTPER":
                        SW.SWComSearch("MarketingCallsearch", "GSTTAXSales", "GSTPER", "", "", "", "", "", "", "", "", "");
                        break;
                    case "GSTPER1":
                        SW.SWComSearch("MarketingCallsearch", "GSTTAXSales", "GSTPER1", "", "", "", "", "", "", "", "", "");
                        break;
                    case "CustomerQuotation":
                        if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT1")
                        {
                            EmployeeName = SWOT_MFG.MdlAuto.StrUserName;
                        }
                        else
                        {
                             EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);

                             EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", EmployeeCode);
                        }

                      SW.SWComSearch("MarketingCallsearch", "CUSTQUOTATION", "CustomerQuotation", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, EmployeeName, "", "", "", "", "", "");
                        break;
                    case "QuotationPart":
                        SW.SWComSearch("MarketingCallsearch", "QUOTATIONPART", "QuotationPart", SWOT_MFG.MdlAuto.StrAccYear,"", "", "", "", "", "", "", "");
                        break;
                    case "PARTENQUIRY":
                        SW.SWComSearch("MarketingCallsearch", "ServicePartWo", "PARTENQUIRY", SWOT_MFG.MdlAuto.StrAccYear, "", "", "", "", "", "", "", "");
                        break;
                    case "Filter1":
                        SW.SWComSearch("MarketingCallsearch", "QUOTATIONFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSEnquiryNo.Text, TxtSCustomerName.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "Filter2":
                        SW.SWComSearch("MarketingCallsearch", "QUOTATIONFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSQuotNo.Text, TxtSCustomerName.Text, TxtFrom.Text, TxtTo.Text, TxtSEnquiryNo.Text, "", "", "");
                        break;
                    case "Filter3":
                        SW.SWComSearch("MarketingCallsearch", "QUOTATIONFILTER3", "Filter3", MdlAuto.StrAccYear, TxtSQuotNo.Text, TxtSEnquiryNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    //case "Location":
                    //    SW.SWComSearch("PurchaseCallSearch", "SUPQUOTLOCATION", "Location", "", "", "", "", "", "", "", "", "");
                    //    break;
                    case "SQuatationNo":
                        // SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSQUATATION", "SQuatationNo", MdlAuto.StrAccYear,TxtSLocationCode.Text,TxtSSupplierCode.Text ,TxtFrom.Text,  TxtTo.Text, "", "", "", "");
                        break;
                    case "SSupplier":
                        //   SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSSUPPLIER", "SSupplier", MdlAuto.StrAccYear, TxtSLocationCode.Text, TxtSQuotNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "SLocation":
                        SW.SWComSearch("PurchaseCallSearch", "SUPQUOTSLOCATION", "SLocation", MdlAuto.StrAccYear, TxtSCustomerName.Text, TxtSQuotNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "");
                        break;
                    case "FR":
                        SW.SWComSearch("MarketingCallsearch", "FR", "FR", "", "", "", "", "", "", "", "", "");
                        break;
                    case "CertificationList":
                        SW.SWComSearch("MarketingCallsearch", "CertificationList", "CertificationList", "", "", "", "", "", "", "", "", "");
                        break;
                    case "TestingList":
                        SW.SWComSearch("MarketingCallsearch", "TestingList", "TestingList", "", "", "", "", "", "", "", "", "");
                        break;
                           case "Category":
                        String Busness = SW.SWGet_Name("BusinessVertical", "Tbl_CustomerHt", "CustomerCode", TxtCustomerCode.Text);
                        SW.SWComSearch("MarketingCallsearch", "Category", "Category", Busness, "", "", "", "", "", "", "", "");
                        break;
                           case "Terms":
                        SW.SWComSearch("MarketingCallsearch", "Terms", "Terms", "", "", "", "", "", "", "", "", "");
                        break;
                           case "Spec":
                        int CurrentRow = FlexGrdSupQuot.RowSel;
                        String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
                        SW.SWComSearch("MarketingCallsearch", "Spec", "Spec", Category, "", "", "", "", "", "", "", "");
                        break;
                           case "Currency":
                        SW.SWComSearch("MarketingCallsearch", "WOCURRENCY", "Currency", "", "", "", "", "", "", "", "", "");
                        break;
                       
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void filter()
        {
            TxtSQuotNo.ForeColor = Color.Gray;
            TxtSQuotNo.Text = "Press F1 For Choose";
            this.TxtSQuotNo.Leave += new System.EventHandler(this.TxtSQuotNo_Leave);
            this.TxtSQuotNo.Enter += new System.EventHandler(this.TxtSQuotNo_Enter);

            TxtSCustomerName.ForeColor = Color.Gray;
            TxtSCustomerName.Text = "Press F1 For Choose";
            this.TxtSCustomerName.Leave += new System.EventHandler(this.TxtSSupplierName_Leave);
            this.TxtSCustomerName.Enter += new System.EventHandler(this.TxtSSupplierName_Enter);

            TxtSCustomerCode.ForeColor = Color.Gray;
            TxtSCustomerCode.Text = "Press F1 For Choose";
            this.TxtSCustomerCode.Leave += new System.EventHandler(this.TxtSSupplierName_Leave);
            this.TxtSCustomerName.Enter += new System.EventHandler(this.TxtSSupplierName_Enter);

            TxtSEnquiryNo.ForeColor = Color.Gray;
            TxtSEnquiryNo.Text = "Press F1 For Choose";
            this.TxtSEnquiryNo.Leave += new System.EventHandler(this.TxtSEnquiryNo_Leave);
            this.TxtSEnquiryNo.Enter += new System.EventHandler(this.TxtSEnquiryNo_Enter);

        }
        public void DisplayTearmsEnquiry(string EnquiryNo)
        {
            FlxTerms.Rows.Count = 1;
            DataTable dt = BL.SelectCustQuot("selectEnquiryTerms", EnquiryNo, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlxTerms.Rows.Add();
                    FlxTerms[i + 1, 1] = dt.Rows[i]["TermsandCondition"].ToString();
                
                }

                SW.SWRowHeaderNocomp(FlxTerms);
            }
            if (FlxTerms.Rows.Count == 1)
            {
                FlxTerms.Rows.Count = 1;
                FlxTerms.Rows.Count = 2;
            }
        }
        public void LoadDocument()
        {
            C1FlexDocument.Rows.Count = 1;
            DataTable dt = BL.SelectCustQuot("CertificationDocument", "", "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    C1FlexDocument.Rows.Count += 1;
                    C1FlexDocument[C1FlexDocument.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);

                }
                SW.SWRowHeaderNocomp(C1FlexDocument);
                if (C1FlexDocument.Rows.Count == 1)
                {
                    C1FlexDocument.Rows.Count = 1;
                    C1FlexDocument.Rows.Count = 2;
                }
            }
        }
        public void DisplaySpecficationEnquiry(string EnquiryNo)
        {
            DataTable dt = BL.SelectCustQuot("SelectQuoSpecfication", EnquiryNo, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                DtDataSpec = dt.Copy();
            }
            //else
            //{
            //    int CurrentRow = FlexGrdSupQuot.RowSel;
            //    String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
            //    DataTable dt1 = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
            //    if (dt1.Rows.Count > 0)
            //    {
            //        for (int i = 0; i < dt1.Rows.Count; i++)
            //        {
            //            FlexSpecification.Rows.Add();
            //            FlexSpecification[i + 1, 1] = dt1.Rows[i]["Specification"].ToString();
            //        }

            //        SW.SWRowHeaderNocomp(FlexSpecification);
            //    }
              
            //}
           
        }
        public void DisplayUploadEnquiry(string EnquiryNo)
        {
            DataTable dt = BL.SelectCustQuot("selectEnquiryExcel", EnquiryNo, "", "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                DtDataUpload = dt.Copy();
            }

        }
        //Show Records
        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            try
            {
                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "SQuatationNo":
                        TxtSQuotNo.Text = FrmViewNew.listvar;
                        TxtSQuotNo.ForeColor = Color.Black;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        LState=SW.SWGet_Name("StateName","Tbl_Location","LocationCode",TxtLocationCode.Text);
                        if (TxtCustomerCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "viwallvendors", "CustomerCode", TxtCustomerCode.Text);
                        }
                        CodeGen();
                        break;
                    case "Currency":
                        txtCurrencyCode.Text = FrmViewNew.listvar;
                        txtCurrencyName.Text = FrmViewNew.ListSubVar;
                        txtCurrencyValue.Focus();
                        break;
                    case "CustomerQuotation":
                        //DataTable dtMIM = new DataTable();
                        //if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT1")
                        //{
                        //    EmployeeName = SWOT_MFG.MdlAuto.StrUserName;
                        //}
                        //else
                        //{
                        //    EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);

                        //    EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", EmployeeCode);

                        //    dtMIM = BL.SelectCustQuot("SelectMIn", TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrAccYear, EmployeeName, "", "", "", "", "", "");
                        //    if (dtMIM.Rows.Count > 0)
                        //    {
                        //        int INCNO = Convert.ToInt16(SW.SWGet_Name("IncNo", "Tbl_EnquiryHd", "EnquiryNo", FrmViewNew.listvar));
                        //        int minincno = Convert.ToInt16(dtMIM.Rows[0]["IncNo"].ToString());
                        //        if (minincno < INCNO)
                        //        {
                        //            MessageBox.Show("Previous EnquiryNo Not Quoted");
                        //            return;
                        //        }

                        //    }
                        //}
                        
                        TxtEnqNo.Text = FrmViewNew.listvar;
                        TxtEnqDate.Text = FrmViewNew.ListSubVar;
                        TxtCustomerCode.Text = FrmViewNew.ListSubVar1;
                        TxtCustomerName.Text = FrmViewNew.ListSubVar2;
                        TxtCustenqNo.Text = FrmViewNew.ListSubVar3;
                        TxtCustEnqDate.Text = FrmViewNew.ListSubVar4;
                        comboBox1.Text = SW.SWGet_Name("OrderType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                        if (comboBox1.Text != "Domestic")
                        {
                            label49.Visible = true;
                            label50.Visible = true;
                            label51.Visible = true;
                            txtCurrencyCode.Visible = true;
                            txtCurrencyName.Visible = true;
                            txtCurrencyValue.Visible = true;
                            groupBox5.Visible = true;
                        }
                        else
                        {
                            label49.Visible = false;
                            label50.Visible = false;
                            label51.Visible = false;
                            txtCurrencyCode.Visible = false;
                            txtCurrencyName.Visible = false;
                            txtCurrencyValue.Visible = false;
                            groupBox5.Visible = false;
                        }
                         DataTable dtCont = new DataTable();
                         dtCont = BL.SelectCustQuot("SelectContractDetails", TxtCustomerCode.Text, "", "", "", "", "", "", "", "");
                         if (dtCont.Rows.Count > 0)
                         {
                             TxtKindAttn.Text = dtCont.Rows[0]["ContactPerson"].ToString();
                             TxtMobile.Text = dtCont.Rows[0]["MobileNo"].ToString();
                         }
                        string duedate = SW.SWGet_Name("DueDate", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                        if (duedate != "")
                        {
                            TxtDueDate.Text = Convert.ToDateTime(duedate).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtDueDate.Text = duedate;
                        }
                        CmbQuotationType.Text = SW.SWGet_Name("EType", "Tbl_EnquiryHd", "EnquiryNo", TxtEnqNo.Text);
                        CostEstimationNo = SW.SWGet_Name("CostEstimationNo", "Tbl_CostEstimationHd", "EnquiryNo", TxtEnqNo.Text);
                        if (CostEstimationNo == "")
                        {
                            DisplayWOCostEstTable(TxtEnqNo.Text);
                        }
                        FlxCertification.Rows.Count = 1;
                        DataTable dt = new DataTable();
                        dt = BL.SelectCustQuot("Certification", "", "", "", "", "", "", "", "", "");
                        if (dt.Rows.Count > 0)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                FlxCertification.Rows.Count += 1;
                                FlxCertification[FlxCertification.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);
                            }
                            SW.SWRowHeaderNocomp(FlxCertification);
                        }
                        FlexTesting.Rows.Count = 1;
                        DataTable dtT = new DataTable();
                        dtT = BL.SelectCustQuot("Testing", "", "", "", "", "", "", "", "", "");
                        if (dtT.Rows.Count > 0)
                        {
                            for (int i = 0; i < dtT.Rows.Count; i++)
                            {
                                FlexTesting.Rows.Count += 1;
                                FlexTesting[FlexTesting.Rows.Count - 1, 1] = Convert.ToString(dtT.Rows[i]["Description"]);
                            }
                            SW.SWRowHeaderNocomp(FlexTesting);
                        }

                        DisplayTearmsEnquiry(FrmViewNew.listvar);
                        DisplaySpecficationEnquiry(FrmViewNew.listvar);
                        DisplayUploadEnquiry(FrmViewNew.listvar);
                        LoadDocument();
                        if (TxtLocationCode.Text != "")
                        {
                            LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                        }
                        if (TxtCustomerCode.Text != "")
                        {
                            VState = SW.SWGet_Name("State", "viwallvendors", "CustomerCode", TxtCustomerCode.Text);
                        }
                        CodeGen();
                        break;
                    case "Category":
                       int CurRow1 = FlexGrdSupQuot.RowSel;
                       FlexGrdSupQuot[CurRow1, 25] = FrmViewNew.listvar;

                        SW.SWRowHeaderNocomp(FlexGrdSupQuot);
                       
                        break;  

                    case "QuotationPart":
                        int CurRow = FlexGrdSupQuot.RowSel;
                        if (SW.SWFlexGridCheckReapted(FlexGrdSupQuot, FrmViewNew.listvar, 1))
                        {
                            FlexGrdSupQuot[CurRow, 1] = FrmViewNew.listvar;
                            FlexGrdSupQuot[CurRow, 2] = FrmViewNew.ListSubVar;
                            FlexGrdSupQuot[CurRow, 3] = FrmViewNew.ListSubVar1;
                            FlexGrdSupQuot[CurRow, 4] = FrmViewNew.ListSubVar3;
                            FlexGrdSupQuot[CurRow, 5] = FrmViewNew.ListSubVar2;
                        }
                        else
                        {
                            MessageBox.Show("Item Code Already Exists", SW.strCompanyName);
                        }
                        SW.SWRowHeaderNocomp(FlexGrdSupQuot);
                        DataTable dt1 = BL.SelectCustQuot("SelectQuoCategoryType", TxtEnqNo.Text, FrmViewNew.ListSubVar, "", "", "", "", "", "", "");

                        if (dt1.Rows.Count > 0)
                         {
                             FlexGrdSupQuot[CurRow, 25] = dt1.Rows[0]["Category"].ToString();
                             FlexGrdSupQuot[CurRow, 26] = dt1.Rows[0]["CategoryType"].ToString();

                         }
                        FlexGrdSupQuot.Col = 6;
                        break;
                    //case "Location":
                    //    TxtQuotDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    //    TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                    //    TxtEnqNo.Focus();
                    //    break;
                    case "Filter2":
                        TxtSEnquiryNo.Text = FrmViewNew.listvar;
                        TxtSEnquiryNo.ForeColor = Color.Black;
                        break;
                    case "Filter1":
                        TxtSQuotNo.Text = FrmViewNew.listvar;
                        TxtSQuotNo.ForeColor = Color.Black;
                        break;
                    case "Filter3":
                        TxtSCustomerCode.Text = FrmViewNew.listvar;
                        TxtSCustomerName.ForeColor = Color.Black;
                        TxtSCustomerName.Text = FrmViewNew.ListSubVar;
                        TxtSCustomerName.ForeColor = Color.Black;
                        break;
                    case "SLocation":
                        //TxtSLocationCode.Text = FrmViewNew.listvar;
                        //TxtSLocationName.Text = FrmViewNew.ListSubVar;
                        //TxtSLocationName.ForeColor = Color.Black;
                        break;
                    case "GSTPER":
                        FlexAdditionalCharges[FlexAdditionalCharges.RowSel, 9] = FrmViewNew.ListSubVar1;
                        break;
                    case "GSTPER1":
                        FlexGrdSupQuot[FlexGrdSupQuot.RowSel, 11] = FrmViewNew.ListSubVar1;
                        break;

                    case "FR":
                        TxtFRNo.Text = FrmViewNew.listvar;
                        TxtCustomerCode.Text = SW.SWGet_Name("CustCode", "Tbl_Feasibility", "EntryNo", TxtFRNo.Text);
                        TxtEnqNo.Text = SW.SWGet_Name("CustEnquiryNo", "Tbl_Feasibility", "EntryNo", TxtFRNo.Text);
                        TxtEnqDate.Text = SW.SWGet_Name("EntryDate", "Tbl_Feasibility", "EntryNo", TxtFRNo.Text);
                        TxtCustenqNo.Text = SW.SWGet_Name("EnquiryNo", "Tbl_Feasibility", "EntryNo", TxtFRNo.Text);
                        TxtCustEnqDate.Text = SW.SWGet_Name("EnquiryDate", "Tbl_Feasibility", "EntryNo", TxtFRNo.Text);
                        TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustomerCode.Text);
                        FlexGrdSupQuot[FlexGrdSupQuot.RowSel, 2] = SW.SWGet_Name("PartNo", "Tbl_Feasibility", "EntryNo", TxtFRNo.Text);
                        FlexGrdSupQuot[FlexGrdSupQuot.RowSel, 3] = SW.SWGet_Name("PartName", "Tbl_EnquiryDt", "PartNo", Convert.ToString(FlexGrdSupQuot[FlexGrdSupQuot.RowSel, 2]));
                        break;
                    case "PARTENQUIRY":
                        int RowCount1 = FlexAdditionalCharges.Rows.Count;
                        if ((FlexAdditionalCharges.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlexAdditionalCharges, FrmViewNew.listvar, 1))
                            {
                                RowCount1 = FlexAdditionalCharges.Rows.Count;
                                FlexAdditionalCharges[RowCount1 - 1, 2] = FrmViewNew.listvar;
                                FlexAdditionalCharges[RowCount1 - 1, 3] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                        }
                        else
                        {
                            int selectRow1 = FlexAdditionalCharges.Row;
                            if (SW.SWFlexGridCheckReapted(FlexAdditionalCharges, FrmViewNew.listvar, 1))
                            {
                                FlexAdditionalCharges[selectRow1, 2] = FrmViewNew.listvar;
                                FlexAdditionalCharges[selectRow1, 3] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                        }
                        break;
                    case "CertificationList":
                        RowCount1 = FlxCertification.Rows.Count;
                        if ((FlxCertification.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlxCertification, FrmViewNew.ListSubVar, 1))
                            {
                                RowCount1 = FlxCertification.Rows.Count;
                                FlxCertification[RowCount1 - 1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxCertification);
                        }
                        else
                        {
                            int selectRow1 = FlxCertification.Row;
                            if (SW.SWFlexGridCheckReapted(FlxCertification, FrmViewNew.ListSubVar, 1))
                            {
                                FlxCertification[selectRow1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxCertification);
                        }
                        break;
                    case "Terms":
                        RowCount1 = FlxTerms.Rows.Count;
                        if ((FlxTerms.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlxTerms, FrmViewNew.listvar, 2))
                            {
                                RowCount1 = FlxTerms.Rows.Count;
                                FlxTerms[RowCount1 - 1, 2] = FrmViewNew.listvar;
                                FlxTerms[RowCount1 - 1, 1] = FlxTerms[RowCount1 - 1, 0];
                            }
                            else
                            {
                                MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxTerms);
                        }
                        else
                        {
                            int selectRow1 = FlxTerms.Row;
                            if (SW.SWFlexGridCheckReapted(FlxTerms, FrmViewNew.listvar, 2))
                            {
                                FlxTerms[selectRow1, 2] = FrmViewNew.listvar;
                                FlxTerms[selectRow1, 1] = FlxTerms[selectRow1, 0];
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxTerms);
                        }
                        break;
                    case "Spec":
                        RowCount1 = FlexSpecification.Rows.Count;
                        if ((FlexSpecification.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlexSpecification, FrmViewNew.listvar, 1))
                            {
                                RowCount1 = FlexSpecification.Rows.Count;
                                FlexSpecification[RowCount1 - 1, 1] = FrmViewNew.listvar;
                               // FlexSpecification[RowCount1 - 1, 1] = RowCount1;
                            }
                            else
                            {
                                MessageBox.Show("This Specification Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexSpecification);
                        }
                        else
                        {
                            int selectRow1 = FlexSpecification.Row;
                            if (SW.SWFlexGridCheckReapted(FlexSpecification, FrmViewNew.listvar, 1))
                            {
                                FlexSpecification[selectRow1, 1] = FrmViewNew.listvar;
                            }
                            else
                            {
                                MessageBox.Show("This Specification Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexSpecification);
                        }
                        break;
                    case "TestingList":
                          RowCount1 = FlexTesting.Rows.Count;
                        if ((FlexTesting.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlexTesting, FrmViewNew.ListSubVar, 1))
                            {
                                RowCount1 = FlexTesting.Rows.Count;
                                FlexTesting[RowCount1 - 1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexTesting);
                        }
                        else
                        {
                            int selectRow1 = FlexTesting.Row;
                            if (SW.SWFlexGridCheckReapted(FlexTesting, FrmViewNew.ListSubVar, 1))
                            {
                                FlexTesting[selectRow1, 1] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlexTesting);
                        }
                        break;
                }
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        //Display Header values
        public void DisplayHeaderTable(String QuotationNo)
        {
            Digit();
            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectHd", QuotationNo, "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            if (dt.Rows.Count > 0)
            {
                TxtIncMat.Text = dt.Rows[0]["IncNo"].ToString();
                TxtRevInc.Text = dt.Rows[0]["RevIncNo"].ToString();
                TxtRevQuotNo.Text = dt.Rows[0]["QuotationNo"].ToString();
                TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                //TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
                {
                    TxtQuotDate.Text = "";
                }
                else
                {
                    TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
                }
                if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                {
                    TxtDueDate.Text = "";
                }
                else
                {
                    TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                }
                TxtEnqNo.Text = dt.Rows[0]["EnquiryNo"].ToString();
                if (Convert.ToString(SW.SWGet_Name("EnquiryDate", "Tbl_EnquiryHd", "EnquiryNo", dt.Rows[0]["EnquiryNo"].ToString())) == "")
                {
                    TxtEnqDate.Text = "";
                }
                else
                {
                    TxtEnqDate.Text = (Convert.ToDateTime(SW.SWGet_Name("EnquiryDate", "Tbl_EnquiryHd", "EnquiryNo", dt.Rows[0]["EnquiryNo"].ToString())).ToString("dd/MM/yyyy"));
                }

                TxtCustomerCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                TxtCustenqNo.Text = SW.SWGet_Name("CustEnquiryNo", "Tbl_EnquiryHd", "EnquiryNo", dt.Rows[0]["EnquiryNo"].ToString());
                if (Convert.ToString(SW.SWGet_Name("CustEnquiryDate", "Tbl_EnquiryHd", "EnquiryNo", dt.Rows[0]["EnquiryNo"].ToString())) == "")
                {
                    TxtCustEnqDate.Text = "";
                }
                else
                {
                    TxtCustEnqDate.Text = (Convert.ToDateTime(SW.SWGet_Name("CustEnquiryDate", "Tbl_EnquiryHd", "EnquiryNo", dt.Rows[0]["EnquiryNo"].ToString())).ToString("dd/MM/yyyy"));
                }
                CmbQuotationType.Items.Clear();
                CmbQuotationType.Items.Add(dt.Rows[0]["QuotationType"].ToString());
                CmbQuotationType.Text = dt.Rows[0]["QuotationType"].ToString();
                TxtKindAttn.Text = dt.Rows[0]["KindAttn"].ToString();
                TxtPackAmt.Text = dt.Rows[0]["Packing"].ToString();
                TxtTotTaxAmt.Text = dt.Rows[0]["TotTaxAmt"].ToString();
                TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                TxtInsurance.Text = dt.Rows[0]["Insurance"].ToString();
                TxtTotal.Text = dt.Rows[0]["Total"].ToString();
                TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[0]["LocationCode"].ToString());
                if (Convert.ToString(dt.Rows[0]["ChkRev"].ToString()) == "1")
                {
                    ChkRev.Checked = true;
                }
                else
                {
                    ChkRev.Checked = false;
                }
                TxtRevisionNo.Text = dt.Rows[0]["RevNo"].ToString();
                if (Convert.ToString(SW.SWGet_NameTwo("RevDate", "Tbl_QuotationHd", "QuotationNo", QuotationNo, "RevNo", dt.Rows[0]["RevNo"].ToString())) == "")
                {
                    TxtRevisionDate.Text = "";
                }
                else
                {
                    TxtRevisionDate.Text = (Convert.ToDateTime(SW.SWGet_NameTwo("RevDate", "Tbl_QuotationHd", "QuotationNo", QuotationNo, "RevNo", dt.Rows[0]["RevNo"].ToString())).ToString("dd/MM/yyyy"));
                }




                //TxtRevQuotNo.Text = dt.Rows[0]["RevQuotNo"].ToString();
                RefQuotNo = dt.Rows[0]["RevQuotNo"].ToString();
                TxtPayment.Text = dt.Rows[0]["Payment"].ToString();
                TxtCGST.Text = dt.Rows[0]["CGST"].ToString();
                TxtSGST.Text = dt.Rows[0]["SGST"].ToString();
                TxtIGST.Text = dt.Rows[0]["IGST"].ToString();
                TxtUTGST.Text = dt.Rows[0]["UTGST"].ToString();
                //TxtRemarks.Text = dt.Rows[0]["Remarks"].ToString();
                TxtDisPer.Text = dt.Rows[0]["DisPer"].ToString();
                TxtDisAmt.Text = dt.Rows[0]["DisAmt"].ToString();
                TxtTax.Text = dt.Rows[0]["Tax"].ToString();
                txtpamnt.Text = dt.Rows[0]["PaymentN"].ToString();
                txtdelry.Text = dt.Rows[0]["DeliveryN"].ToString();
                txttrans.Text = dt.Rows[0]["Trans"].ToString();
                txtvalidity.Text = dt.Rows[0]["Validity"].ToString();
                TxtMobile.Text = dt.Rows[0]["MobileNo"].ToString();
                if (TxtLocationCode.Text != "")
                {
                    LState = SW.SWGet_Name("StateName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                }
                if (TxtCustomerCode.Text != "")
                {
                    VState = SW.SWGet_Name("State", "viwallvendors", "CustomerCode", TxtCustomerCode.Text);
                }
                CmpApprovedStatus.Text = dt.Rows[0]["ApprovalStatus"].ToString();
                CmbStatus.Items.Clear();
                CmbStatus.Items.Add(dt.Rows[0]["Status"].ToString());
                CmbStatus.Text = Convert.ToString(dt.Rows[0]["Status"]);
                lblMR.Text = Convert.ToString(dt.Rows[0]["ModifiedReason"]);
                TxtmodifiedReason.Text = Convert.ToString(dt.Rows[0]["ModifiedReason"]);
                ChkRev.Visible = true;
                comboBox1.Text = dt.Rows[0]["OrderType"].ToString();
                txtCurrencyCode.Text = dt.Rows[0]["CurrencyCode"].ToString();
                txtCurrencyName.Text = dt.Rows[0]["CurrencyName"].ToString();
                txtCurrencyValue.Text = dt.Rows[0]["CurrencyValue"].ToString();
                TxtPreparedby.Text = dt.Rows[0]["UserId"].ToString();
                if (comboBox1.Text != "Domestic")
                {
                    label49.Visible = true;
                    label50.Visible = true;
                    label51.Visible = true;
                    txtCurrencyCode.Visible = true;
                    txtCurrencyName.Visible = true;
                    txtCurrencyValue.Visible = true;
                    groupBox5.Visible = true;
                    txtCurrencyCode.Enabled = true;
                }
                else
                {
                    label49.Visible = false;
                    label50.Visible = false;
                    label51.Visible = false;
                    txtCurrencyCode.Visible = false;
                    txtCurrencyName.Visible = false;
                    txtCurrencyValue.Visible = false;
                    groupBox5.Visible = false;
                }
            }
            SW.SWRowHeaderNocomp(FlexGrdSupQuot);
        }

        public void DisplayWOCostEstTable(string EnquiryNo)
        {
            try
            {
                DataTable FPending = new DataTable();
                FPending = BL.SelectCustEnq("FeasibilityPending", EnquiryNo, "", "", "", "", "", "");
                if (FPending.Rows.Count > 0)
                {
                    MessageBox.Show("Feasibility Review is Pending for Item: " + Convert.ToString(FPending.Rows[0]["Partno"]), SW.strCompanyName);
                    return;
                
                }
                DataTable dt = new DataTable();
               
               dt = BL.SelectCustEnq("Quotation", EnquiryNo, "", "", "", "", "", "");
                int row = dt.Rows.Count;
                FlexGrdSupQuot.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexGrdSupQuot.Rows.Add();
                        //FlexGrdSupQuot[i + 1, 0] = dt.Rows[i]["SINo"].ToString();
                        FlexGrdSupQuot[i + 1, 2] = dt.Rows[i]["PartNo"].ToString();
                        FlexGrdSupQuot[i + 1, 3] = SW.SWGet_NameTwo("PartName", "Tbl_EnquiryDt", "PartNo", dt.Rows[i]["PartNo"].ToString(), "EnquiryNo", TxtEnqNo.Text);
                        FlexGrdSupQuot[i + 1, 4] = dt.Rows[i]["Quantity"].ToString();
                        FlexGrdSupQuot[i + 1, 5] = SW.SWGet_Name("Uom", "Tbl_EnquiryDt", "PartNo", dt.Rows[i]["PartNo"].ToString());
                        FlexGrdSupQuot[i + 1, 11] = dt.Rows[i]["percentage"].ToString();
                        FlexGrdSupQuot[i + 1, FlexGrdSupQuot.Cols.Count - 1] = "Click";
                        FlexGrdSupQuot[i + 1, 25] = dt.Rows[i]["Category"].ToString();
                        FlexGrdSupQuot[i + 1, 26] = dt.Rows[i]["CategoryType"].ToString();

                    }
                }
               
              
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string QuotationNo,string EnquiryNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectDt", QuotationNo, EnquiryNo, "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexGrdSupQuot.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexGrdSupQuot.Rows.Add();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 1] = dt.Rows[i]["CostEstimationNo"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 2] = dt.Rows[i]["PartNo"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 3] = SW.SWGet_NameTwo("PartName", "Tbl_EnquiryDt", "PartNo", dt.Rows[i]["PartNo"].ToString(), "EnquiryNo", TxtEnqNo.Text);
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 4] = dt.Rows[i]["Qty"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 5] = dt.Rows[i]["UOM"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 6] = dt.Rows[i]["Rate"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 7] = dt.Rows[i]["Amount"].ToString();

                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 8] = dt.Rows[i]["DiscountPer"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 9] = dt.Rows[i]["DiscountAmount"].ToString();

                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 10] = dt.Rows[i]["OtherCost"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 11] = dt.Rows[i]["TaxPer"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 12] = dt.Rows[i]["CGSTPer"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 13] = dt.Rows[i]["CGSTAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 14] = dt.Rows[i]["SGSTPer"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 15] = dt.Rows[i]["SGSTAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 16] = dt.Rows[i]["IGSTPer"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 17] = dt.Rows[i]["IGSTAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 18] = dt.Rows[i]["UTGSTPer"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 19] = dt.Rows[i]["UTGSTAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 20] = dt.Rows[i]["Packing"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 21] = dt.Rows[i]["PackingAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 22] = dt.Rows[i]["Forwarding"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 23] = dt.Rows[i]["ForwardingAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 24] = dt.Rows[i]["TotalAmount"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 25] = dt.Rows[i]["Category"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 26] = dt.Rows[i]["CategoryType"].ToString();
                    FlexGrdSupQuot[FlexGrdSupQuot.Rows.Count - 1, 29] = dt.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(FlexGrdSupQuot);
            }
            else
            {
                FlexGrdSupQuot.Rows.Count = 1;
                FlexGrdSupQuot.Rows.Count = 2;
            }

        }
        public void DisplayDtAdditionalTable(string QuotationNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectAdditionalDt", QuotationNo, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexAdditionalCharges.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexAdditionalCharges.Rows.Add();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 2] = dt.Rows[i]["PartNo"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 3] = SW.SWGet_Name("ServiceName", "Tbl_Service", "ServiceCode", dt.Rows[i]["PartNo"].ToString());
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 4] = dt.Rows[i]["Qty"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 5] = dt.Rows[i]["UOM"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 6] = dt.Rows[i]["Rate"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 7] = dt.Rows[i]["Amount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 9] = dt.Rows[i]["TaxPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 10] = dt.Rows[i]["CGSTPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 11] = dt.Rows[i]["CGSTAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 12] = dt.Rows[i]["SGSTPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 13] = dt.Rows[i]["SGSTAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 14] = dt.Rows[i]["IGSTPer"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 15] = dt.Rows[i]["IGSTAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 18] = dt.Rows[i]["TotalAmount"].ToString();
                    FlexAdditionalCharges[FlexAdditionalCharges.Rows.Count - 1, 19] = dt.Rows[i]["Remarks"].ToString();
                }
                SW.SWRowHeaderNocomp(FlexAdditionalCharges);
            }

        }
        public void DisplayDtTermsTable(string QuotationNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectTermsDt", QuotationNo, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlxTerms.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxTerms.Rows.Add();
                    FlxTerms[FlxTerms.Rows.Count - 1, 2] = Convert.ToString(dt.Rows[i]["Terms"]);
                    FlxTerms[FlxTerms.Rows.Count - 1, 1] = FlxTerms[FlxTerms.Rows.Count - 1, 0];
                }
                SW.SWRowHeaderNocomp(FlxTerms);
            }
            else
            {
                FlxTerms.Rows.Count = 1;
                FlxTerms.Rows.Count = 2;
            }

        }

        public void DisplayDocTable(string QuotationNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectDocDt", QuotationNo, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            C1FlexDocument.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    C1FlexDocument.Rows.Add();
                    C1FlexDocument[C1FlexDocument.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Document"]);
                    C1FlexDocument[C1FlexDocument.Rows.Count - 1, 2] = Convert.ToInt32(dt.Rows[i]["Applicable"]);
                }
                SW.SWRowHeaderNocomp(C1FlexDocument);
            }
            else
            {
                C1FlexDocument.Rows.Count = 1;
                C1FlexDocument.Rows.Count = 2;
            }

        }
            

        public void DisplayDtCertificateTable(string QuotationNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectCertificateDt", QuotationNo, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlxCertification.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlxCertification.Rows.Add();
                    FlxCertification[FlxCertification.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 2] = Convert.ToInt32(dt.Rows[i]["Applicable"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 3] = Convert.ToString(dt.Rows[i]["InspectionBy"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 4] = Convert.ToString(dt.Rows[i]["PaidBy"]);
                    FlxCertification[FlxCertification.Rows.Count - 1, 5] = Convert.ToString(dt.Rows[i]["Charges"]);
                }
                SW.SWRowHeaderNocomp(FlxCertification);
            }
            else
            {
                FlxCertification.Rows.Count = 1;
                FlxCertification.Rows.Count = 2;
            }

        }
        public void DisplayDtTestingTable(string QuotationNo)
        {

            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectTestingDt", QuotationNo, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexTesting.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    FlexTesting.Rows.Add();
                    FlexTesting[FlexTesting.Rows.Count - 1, 1] = Convert.ToString(dt.Rows[i]["Description"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 2] = Convert.ToInt32(dt.Rows[i]["Applicable"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 3] = Convert.ToString(dt.Rows[i]["InspectionBy"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 4] = Convert.ToString(dt.Rows[i]["PaidBy"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 5] = Convert.ToString(dt.Rows[i]["Charges"]);
                    FlexTesting[FlexTesting.Rows.Count - 1, 6] = Convert.ToString(dt.Rows[i]["Value"]);
                }
                SW.SWRowHeaderNocomp(FlexTesting);
            }
            else
            {
                FlexTesting.Rows.Count = 1;
                FlexTesting.Rows.Count = 2;
            }

        }
        public void DisplayDtUploadTable(string QuotationNo)
        {
            DtDataUpload.Rows.Clear();
            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("SelectUploadDt", QuotationNo, "", "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            FlexUpload.Rows.Count = 1;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {

                    //FlexUpload.Rows.Add();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 0] = dt.Rows[i]["DrawingNo"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 1] = dt.Rows[i]["Path"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 2] = dt.Rows[i]["DrawingRevisionNo"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 3] = Convert.ToDateTime(dt.Rows[i]["CreatedDate"]).ToString("dd/MM/yyyy");
                    //FlexUpload[FlexUpload.Rows.Count - 1, 4] = dt.Rows[i]["DrawingOwner"].ToString();
                    //FlexUpload[FlexUpload.Rows.Count - 1, 5] = dt.Rows[i]["DrawingBy"].ToString();
                    DtDataUpload = dt.Copy();

                }
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            else
            {
                FlexUpload.Rows.Count = 1;
                FlexUpload.Rows.Count = 2;
            }

        }

        //Quotation No KeyPress For Call F1 Search
        private void TxtQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Quotation No Valiodated
        private void TxtQuotNo_Validated(object sender, EventArgs e)
        {
            if (TxtQuotNo.Text != "")
            {
                if (StrAction == "Save")
                {
                    if (SW.ChkRepeatData("SupQuotHd", "QuotationNo", TxtQuotNo.Text + "/" + TxtAccYear.Text) == false)
                    {
                        TxtQuotNo.Text = "";
                        TxtQuotNo.Focus();
                    }
                }
            }
        }

        //Quotation Date Key Press
        private void TxtQuotDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;


        }

        ////Enquiry No Enter For F1 Lable Show
        private void TxtEnqNo_Enter(object sender, EventArgs e)
        {
            //if (StrAction == "Save")
            //{
            //    LblHelp.Visible = true;
            //}
        }

        //Enquiry No KeyPress For Call F1 Search
        private void TxtEnqNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("CustomerQuotation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        //Enquiry Date Leave For Date Lable Hide
        private void TxtEnqDate_Leave(object sender, EventArgs e)
        {

            if (TxtEnqDate.Text != "")
            {
                if (TxtCustEnqDate.Text.Length < 10)
                {
                    SW.IsDate(TxtEnqDate.Text);
                    TxtEnqDate.Clear();
                    TxtEnqDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Quotation Date") == false)
                    {
                        TxtEnqDate.Clear();
                        TxtEnqDate.Focus();
                    }
                }
            }
        }


        //Enquiry Date Key Press
        private void TxtEnqDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtEnqDate);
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

        //Cann't change the supplier name 
        private void TxtSupName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Cann't change the supplier code
        private void TxtSupCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        //Quotation Ref Date Leave For Date Lable Hide
        private void TxtQuotRefDate_Leave(object sender, EventArgs e)
        {

            if (TxtCustEnqDate.Text != "")
            {

                if (TxtCustEnqDate.Text.Length < 10)
                {
                    SW.IsDate(TxtCustEnqDate.Text);
                    TxtCustEnqDate.Clear();
                    TxtCustEnqDate.Focus();
                }
                else
                {
                    if (SW.ValidateLeafYear(TxtCustEnqDate) == false)
                    {
                        if (SW.EntryDtChk("Quotation Referance Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtCustEnqDate.Text), "Quotation Date") == false)
                        {
                            TxtCustEnqDate.Clear();
                            TxtCustEnqDate.Focus();
                        }
                    }
                    else
                    {
                        MessageBox.Show("Invalid date");
                    }
                }
            }

        }

        //Quotation Ref Date Key Press
        private void TxtQuotRefDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            int keyascii = 0;
            keyascii = Convert.ToInt32(e.KeyChar);

            if ((int)e.KeyChar != (int)Keys.Enter & (int)e.KeyChar != (int)Keys.Back & (int)e.KeyChar != (int)Keys.Escape)
            {
                if (SW.SWDateChar(keyascii) != 0)
                {
                    e.Handled = true;
                    SW.SWDate(keyascii, TxtCustEnqDate);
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
        //calculate amount and total
        private void GrdSupQut_KeyUp(object sender, KeyEventArgs e)
        {
            //try
            //{
            //    CalTotal();
            //}

            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        //Cnn't change the total textbox
        private void TxtTotal_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtAccYear_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtSuppName_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtTotal_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtQuotRefNo_Validated(object sender, EventArgs e)
        {
            SW.TextValidate(TxtCustenqNo, 2, 20, "CustomerEnquiryNo");

            if (StrAction == "Save")
            {
                if (TxtCustenqNo.Text != "")
                {
                    String Tmpvar = "";
                    Tmpvar = SW.SWGetTblFld("CustomerEnquiryNo", "SupQuotHd", "SupplierCode", TxtCustomerCode.Text, "AccYear", TxtAccYear.Text, "CustomerEnquiryNo", TxtCustenqNo.Text);
                    if (Tmpvar != "")
                    {
                        if (MessageBox.Show("This Customer Enquiry No  Already Exist", SW.strCompanyName, MessageBoxButtons.OK) == DialogResult.OK)
                        {
                            TxtCustenqNo.Clear();
                            TxtCustenqNo.Focus();
                        }
                    }
                }
            }
        }



        private void TxtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }
        private void FrmSupQuot_FormClosing(object sender, FormClosingEventArgs e)
        {
            
            SW.SetFunctionalrights("Marketing", "Customer Quotation");           
            e.Cancel = true;
            if (data != "1")
            {
                SW.SWCallSave(this, "EXIT");
            }
            SW.SWFormButtonStatus(this, "Exit");

        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
                CmpApprovedStatus.Text = "Pending";
                //CodeGen();
            }
            else if (BtnSubmit.Text == "&Update")
            {
                StrAction = "Update";
            }
            else if (BtnSubmit.Text == "&Approve")
            {
                AFlag = "A";
                StrAction = "Approve";
                if (TxtmodifiedReason.Text != "")
                {
          
                    MessageBox.Show("Modified Reason should be empty", CompanyName);
                    return;
                }
            }
            else if (DtDataUpload.Rows.Count < 1)
            {
                if (MdlAuto.CompanyName == "METALLIC BELLOWS (INDIA) PVT.LTD.")
                {
                    MessageBox.Show("Attachments should Not be empty", CompanyName);
                    return;
                }
            }
            else
            {
                if (data != "3")
                {
                    StrAction = "Update";
                    //if (ChkRev.Checked == true)
                    //{
                    //    RevGen();
                    //}
                    string Approval = "";
                    Approval = SW.SWGet_Name("ApprovalStatus", "Tbl_QuotationHd", "QuotationNo", Convert.ToString(TxtLocationCode.Text + TxtQuotNo.Text + '/' + TxtAccYear.Text));
                    if (Approval == "Approved")
                    {
                        if (ChkRev.Checked == false)
                        {
                            MessageBox.Show("please Click the Revision", CompanyName);
                            return;

                        }
                    }
                    
                }
                if (SW.ChkReverseData("This Quotation No", "Tbl_CustPo1Hd", "QuotationNo", Convert.ToString(TxtLocationCode.Text + TxtQuotNo.Text + '/' + TxtAccYear.Text), "", "", "Work Order"))
                {
                    StrAction = "Update";
                }
               
                else
                {
                    return;
                }
            }
            //if ((SW.ValidateForm(this)))
            //{
                if (CostEstimationNo == "")
                {
                    if (comboBox1.Text != "Export")
                    {
                        FlexGrdSupQuot.Tag = "OSSNSNNOOONOOOOOOOOOOOOOOOOOOOOOO";
                    }
                    else
                    {
                        FlexGrdSupQuot.Tag = "OSSNSNNOOOOOOOOOOOOOOOOOOOOOOOOOO";
                    }
                    if (DtDataUpload.Rows.Count < 1)
                    {
                        if (MdlAuto.CompanyName == "METALLIC BELLOWS (INDIA) PVT.LTD.")
                        {
                            MessageBox.Show("Attachments should Not be empty", CompanyName);
                            return;
                        }
                    }

                    if (SW.SWFlxGridValidate(FlexGrdSupQuot))
                    {
                        if (data != "3")
                        {
                            String S = SW.SWGet_Name("ApprovalStatus", "Tbl_QuotationHd", "QuotationNo", TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text);
                            if (S == "Approved")
                            {
                                if (ChkRev.Checked != true)
                                {
                                    MessageBox.Show("Please Tick the Revision");
                                    return;
                                }

                                else
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }

                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }

                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }


                       
                    }
                }

                else
                {
                    if (comboBox1.Text != "Export")
                    {
                        FlexGrdSupQuot.Tag = "OSSNSNNOOONOOOOOOOOOOOOOOOOOOOOO";
                    }
                    else
                    {
                        FlexGrdSupQuot.Tag = "OSSNSNNOOOOOOOOOOOOOOOOOOOOOOOOO";
                    }
                    if (DtDataUpload.Rows.Count < 1)
                    {
                        if (MdlAuto.CompanyName == "METALLIC BELLOWS (INDIA) PVT.LTD.")
                        {
                            MessageBox.Show("Attachments should Not be empty", CompanyName);
                            return;
                        }
                    }
                    if (SW.SWFlxGridValidate(FlexGrdSupQuot))
                    {
                        if (data != "3")
                        {
                            String S = SW.SWGet_Name("ApprovalStatus", "Tbl_QuotationHd", "QuotationNo", TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text);
                            if (S == "Approved")
                            {
                                if (ChkRev.Checked != true)
                                {
                                    MessageBox.Show("Please Tick the Revision");
                                    return;
                                }
                                else
                                {
                                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        ChangeRecord(StrAction);
                                    }
                                }

                            }
                            else
                            {
                                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                {
                                    ChangeRecord(StrAction);
                                }
                            }

                        }
                        else
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
                            }
                        }
                    }
                }
            //}

        }

        private void TxtQuotDate_Leave(object sender, EventArgs e)
        {
            if (TxtQuotDate.Text != "")
            {
                if (TxtQuotDate.Text.Length < 10)
                {
                    SW.IsDate(TxtQuotDate.Text);
                    TxtQuotDate.Clear();
                    TxtQuotDate.Focus();
                }
                else
                {
                    if (SW.EntryDtChkGrt("Quotation Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtQuotDate.Text), "Enquiry Date") == false)
                    {
                        TxtQuotDate.Text = "";
                        TxtQuotDate.Focus();
                    }
                }
            }
        }

        private void TxtEnqNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("CustomerQuotation");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.Show(this);
            }
        }

        private void TxtEnqNo_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CustomerQuotation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                CmbQuotationType.SelectedIndex = 0;
                FlexGrdSupQuot.Rows.Count = 1;
                //FlexGrdQuotEnq.Rows.Count = 1;
                SW.SetFunctionalrights("Marketing", "Customer Quotation");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                FlexGrdSupQuot.Rows.Count = 2;
                BtnSubmit.Enabled = true;
              //  TxtQuotDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");               
                Digit();
                ChkRev.Visible = false;
                TxtLocationCode.Focus();
                SW.SWRowHeaderNocomp(FlexGrdSupQuot);
                FlexAdditionalCharges.Rows.Count = 1;
                FlexAdditionalCharges.Rows.Count = 2;
                FlxTerms.Rows.Count = 1;
                FlxTerms.Rows.Count = 2;
                FlexUpload.Rows.Count = 1;
                FlexUpload.Rows.Count = 2;

                C1FlexDocument.Rows.Count = 1;
                C1FlexDocument.Rows.Count = 2;

                FlxCertification.Rows.Count = 1;
                FlxCertification.Rows.Count = 2;
               
                FlexTesting.Rows.Count = 1;
                FlexTesting.Rows.Count = 2;
                FlexSpecification.Rows.Count = 1;
                FlexSpecification.Rows.Count = 2;
                DtData.Rows.Clear();
                //DtDataTerms.Rows.Clear();
                //DtDataAdditional.Rows.Clear();
                DtDataSpec.Rows.Clear();
                //DtDataTesting.Rows.Clear();
                //DtDataDoc.Rows.Clear();
                DtDataUpload.Rows.Clear();
                //DtDataCertificate.Rows.Clear();
                //LblAttachment.Visible = true;
                //LblAttachment.Text = "Attachment Not Available";
                //LblAttachment.ForeColor = Color.Red;
                CmbStatus.Text = "Pending";
            }
        }

        private void TxtSQuotNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter1");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            FrmV.ShowDialog(this);
        }

        private void TxtSQuotNo_Enter(object sender, EventArgs e)
        {
            if (TxtSQuotNo.Text == "Press F1 For Choose")
            {
                TxtSQuotNo.Text = "";
                TxtSQuotNo.ForeColor = Color.Black;
            }
        }

        private void TxtSQuotNo_Leave(object sender, EventArgs e)
        {
            if (TxtSQuotNo.Text.Length == 0)
            {
                TxtSQuotNo.Text = "Press F1 For Choose";
                TxtSQuotNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSQuotNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Filter1");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtSQuotNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }

            }

            else
            {
                e.Handled = true;
            }

        }

        private void TxtSQuotNo_TextChanged(object sender, EventArgs e)
        {

            //if (TxtSQuotNo.Text != "")
            // {
            //    FillGrid("Textchanged");
            //}
        }

        private void BtnShow_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            TxtSQuotNo.Focus();
            TxtSQuotNo.Clear();
            TxtSCustomerCode.Clear();
            TxtSCustomerName.Clear();
            filter();

        }






        private void FrmSupQuot_Activated(object sender, EventArgs e)
        {
            try
            {
                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "Supplier Quotation", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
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

        private void TblCtrlSuppQuot_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (TblCtrlSuppQuot.SelectedTab.Text == "Edit")
                {
                    if (FlexGrdSupQuot.Rows.Count > 1)
                    {
                        DtData.Rows.Clear();
                        FlexGrdSupQuot.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        filter();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtEnqNo.Enabled = true;
                        }
                        else
                        {
                            TxtEnqNo.Enabled = false;
                        }

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        FlexGrdSupQuot.Rows.Count = 2;
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtEnqNo.Enabled = true;
                        }
                        else
                        {
                            TxtEnqNo.Enabled = false;
                        }

                        FillGrid("FillGrid1");
                        TxtPageNo.ReadOnly = true;
                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        TxtPageNo.Text = "1";
                        BtnFirst.Visible = false;
                        BtnLast.Visible = false;
                        BtnPrevious.Visible = false;
                        BtnNext.Visible = false;
                    }
                }

                else
                {
                    //TxtQuotDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData.Rows.Clear();
                        FlexGrdSupQuot.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FlexGrdSupQuot.Rows.Count = 2;
                       // TxtQuotDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtEnqNo.Focus();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustomerCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustomerCode.Enabled = false;
                        }

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void DTP3_ValueChanged_1(object sender, EventArgs e)
        {
            TxtCustEnqDate.Text = Convert.ToDateTime(DTP3.Text).ToString("dd/MM/yyyy");
        }

        private void DTP2_Validated_1(object sender, EventArgs e)
        {

            if (TxtEnqDate.Text != "")
            {
                if (SW.EntryDtChkGrt("Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtEnqDate.Text), "Quotation Date") == false)
                {
                    TxtEnqDate.Clear();
                    TxtEnqDate.Focus();
                }
            }
        }

        private void DTP3_Validated_1(object sender, EventArgs e)
        {
            if ((TxtCustEnqDate.Text != ""))
            {
                if (SW.EntryDtChk("Customer Enquiry Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtCustEnqDate.Text), "Quotation Date") == false)
                {
                    TxtCustEnqDate.Clear();
                    TxtCustEnqDate.Focus();
                }
            }
        }

        private void TxtEnqNo_Leave(object sender, EventArgs e)
        {
            //LblHelp.Visible = false;
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            LblHelp1.Visible = true;
        }

        private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.CheckDateKeypress(TxtFrom, e);

        }

        private void TxtFrom_Leave(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void TxtFrom_TextChanged(object sender, EventArgs e)
        {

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



        private void TxtTo_TextChanged(object sender, EventArgs e)
        {



        }

        private void DTP4_Validated(object sender, EventArgs e)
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

        private void DTP4_ValueChanged(object sender, EventArgs e)
        {
            if (DTP4.Text != "")
            {

                TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }

        }

        private void DTP5_Validated(object sender, EventArgs e)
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

        private void DTP5_ValueChanged(object sender, EventArgs e)
        {

            TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");

        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
        }

        private void txtfileupload_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtfileupload_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void BtnPreview_Click(object sender, EventArgs e)
        {


        }

        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            TxtEnqNo.Focus();
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.SWNumeric(TxtDelivery.Text, e);

        }

        private void TxtInsurance_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.SWNumeric(TxtInsurance.Text, e);

        }

        private void TxtPayment_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.PageNoNumeric(TxtPayment, e);

        }


        #region Pagination

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (Convert.ToDouble(FlexGrdQuotEnq.Rows.Count) > 2)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlexGrdQuotEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    if (Convert.ToInt32(TxtPageNo.Text) - 1 < this.TotalPage)
                    {
                        CurrentPageIndex = Convert.ToInt32(TxtPageNo.Text);
                        FillGrid("FillGrid");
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
            DataTable dt = new DataTable();
            dt = BL.SelectCustQuot("FillGrid", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }
        }

        private void FillGrid(string Event)
        {

            //FlexGrdQuotEnq.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "FillGrid")
            {
                dt = BL.SelectCustQuot("FillGrid", "", "", "", "", "", "", "", "", MdlAuto.StrAccYear);
            }
            if (Event == "Get")
            {
                dt = BL.SelectCustQuot("Get", TxtSQuotNo.Text, TxtSEnquiryNo.Text, TxtSCustomerCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", MdlAuto.StrAccYear);
            }
            else if (Event == "FillGrid1")
            {
                dt = BL.SelectCustQuot("FillGrid1", TxtQuotNo.Text, TxtSEnquiryNo.Text, TxtSCustomerCode.Text, TxtFrom.Text, TxtTo.Text, "", CurrentPageIndex.ToString(), CmbPageSize.Text, MdlAuto.StrAccYear);
            }
            FillData(dt, Event);
        }

        private void FillData(DataTable Filldt, String Event)
        {
           // FlexGrdQuotEnq.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {

                FlexGrdQuotEnq.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlexGrdQuotEnq);
            }
            else
            {
                FlexGrdQuotEnq.DataSource = Filldt;
                FlexGrdQuotEnq.Refresh();
            }
            //for (int i = 0; i < Filldt.Rows.Count; i++)
            //{
            //    FlexGrdQuotEnq.Rows.Add();
            //    if (Event == "FillGrid1")
            //    {
            //        FlexGrdQuotEnq[i + 1, 0] = Filldt.Rows[i]["Rownumber"].ToString();

            //    }
            //    FlexGrdQuotEnq[i + 1, 1] = Filldt.Rows[i]["QuotationNo"].ToString();
            //    FlexGrdQuotEnq[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["QuotationDate"]).ToString("dd/mm/yyyy");
            //    FlexGrdQuotEnq[i + 1, 3] = Filldt.Rows[i]["EnquiryNo"].ToString();
            //    FlexGrdQuotEnq[i + 1, 4] = Convert.ToDateTime(Filldt.Rows[i]["EnquiryDate"].ToString());
            //    FlexGrdQuotEnq[i + 1, 5] = Filldt.Rows[i]["CustomerCode"].ToString();
            //    FlexGrdQuotEnq[i + 1, 6] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());

            //}
               /* for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdQuotEnq.Rows.Add();
                    if (Event == "FillGrid1")
                    {
                        FlexGrdQuotEnq[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    }
                    FlexGrdQuotEnq[i + 1, 1] = Filldt.Rows[i]["QuotationNo"].ToString();
                    FlexGrdQuotEnq[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                    FlexGrdQuotEnq[i + 1, 3] = Filldt.Rows[i]["EnquiryNo"].ToString();
                    FlexGrdQuotEnq[i + 1, 4] = Convert.ToDateTime(Filldt.Rows[i]["EnquiryDate"].ToString());
                    FlexGrdQuotEnq[i + 1, 5] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FlexGrdQuotEnq[i + 1, 6] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                }*/
            
            //SW.SWRowHeaderNocomp(FlexGrdQuotEnq);
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdQuotEnq.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                    if (Convert.ToInt32(TxtPageNo.Text) > TotalPage)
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

        private void BtnLast_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = TotalPage;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");

        }

        private void BtnNext_Click(object sender, EventArgs e)
        {
            if (this.CurrentPageIndex < this.TotalPage)
            {
                this.CurrentPageIndex++;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnFirst_Click(object sender, EventArgs e)
        {

            if (this.CurrentPageIndex > 1)
            {
                this.CurrentPageIndex--;
                TxtPageNo.Text = CurrentPageIndex.ToString();
                FillGrid("FillGrid1");
            }
        }

        private void BtnPrevious_Click(object sender, EventArgs e)
        {
            this.CurrentPageIndex = 1;
            TxtPageNo.Text = CurrentPageIndex.ToString();
            FillGrid("FillGrid1");
        }



        #endregion

        private void FlexGrdSupQuot_Enter(object sender, EventArgs e)
        {
            if (FlexGrdSupQuot.ColSel == 7 || FlexGrdSupQuot.ColSel == 8)
            {
                //CalTotal();
                CalTotal();
            }
        }

        private void FlexGrdSupQuot_Leave(object sender, EventArgs e)
        {

            //CalTotal();
            CalTotal();
            LblHlp.Visible = false;
            LblInsert.Visible = false;
            LblDelete.Visible = false;
        }

        private void FlexGrdSupQuot_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                if (CostEstimationNo != "" && CostEstimationNo != null)
                {
                    if (FlexGrdSupQuot.ColSel == 1)
                    {
                        if (BtnSubmit.Text != "&Approve")
                        {
                            Callsearch("QuotationPart");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                if (FlexGrdSupQuot.ColSel == 11)
                {
                    if (BtnSubmit.Text != "&Approve")
                    {
                        Callsearch("GSTPER1");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                }
                if (FlexGrdSupQuot.ColSel == 25)
                {
                    if (BtnSubmit.Text != "&Approve")
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                }
            }
            if (e.KeyCode == Keys.F2)
            {
                InnerDataDel(DtDataUpload);
                if (FlexGrdSupQuot.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdSupQuot);
                    SW.SWRowHeaderNocomp(FlexGrdSupQuot);
                }
            }
            if (FlexGrdSupQuot.ColSel == 10)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = FlexGrdSupQuot.RowSel;
                    int Col = FlexGrdSupQuot.ColSel;

                    FlexGrdSupQuot.Clear(ClearFlags.Content, Row, Col);

                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGrdSupQuot);
                SW.SWRowHeaderNocomp(FlexGrdSupQuot);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGrdSupQuot, FlexGrdSupQuot.Cols.Count, 13);
            }


        }
        //calculate amount and total
        private void FlexGrdSupQuot_KeyUp(object sender, KeyEventArgs e)
        {
            //CalTotal();
            CalTotal();
        }
        private void DisplayEnquiryDetails()
        {
            int SelectedRow = FlexGrdSupQuot.Row;

            DataTable dt = BL.SelectCustQuot("selectEnquiryExcel", TxtEnqNo.Text, Convert.ToString(FlexGrdSupQuot[SelectedRow, 2]), "", "", "", "", "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlexUpload.Rows.Add();
                    FlexUpload[i + 1, 0] = dt.Rows[i]["DrawingNo"].ToString();
                    FlexUpload[i + 1, 1] = dt.Rows[i]["path"].ToString();
                }

                SW.SWRowHeaderNocomp(FlexSpecification);
            }
            if (FlexUpload.Rows.Count == 1)
            {
                FlexUpload.Rows.Count = 1;
                FlexUpload.Rows.Count = 2;
            }
        }

        private void FlexGrdSupQuot_Click(object sender, EventArgs e)
        {
            int SelectedRow=FlexGrdSupQuot.Row;
            //CalTotal();
            CalTotal();
            if (FlexGrdSupQuot.ColSel == 28)
            {
                TxtFPartCode.Text = Convert.ToString(FlexGrdSupQuot[SelectedRow, 2]);

                if (DtDataUpload.Rows.Count >= 1)
                {
                    FillInnerGrid(DtDataUpload, "DtDataUpload");
                    if (FlexUpload.Rows.Count == 1)
                    {
                        FlexUpload.Rows.Count = 1;
                        FlexUpload.Rows.Count = 2;
                    }
                }
                else
                {
                    if (FlexUpload.Rows.Count == 1)
                    {
                        FlexUpload.Rows.Count = 1;
                        FlexUpload.Rows.Count = 2;
                    }
                }
               
                panel1.Visible = true;
                panel1.BringToFront();
                FlexUpload.Visible = true;
            }

            int CurrentRow = FlexGrdSupQuot.RowSel;
            if (FlexGrdSupQuot.ColSel == 26)
            {
                String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
                DataTable dt = BL.SelectCustQuot("SelectQuoCategoryType", Category, "", "", "", "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    CmpType.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        CmpType.Items.Add(Convert.ToString(dt.Rows[i]["TypeOfCategory"]));
                    }

                }

            }

            if (FlexGrdSupQuot.ColSel == 27)
            {

                //if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6])))
                //{
                FlexSpecification.Rows.Count = 1; 
                TxtPartCode1.Text =Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]);
                TxtCategory.Text = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
                TxtInnerCateogryType.Text = Convert.ToString(FlexGrdSupQuot[CurrentRow, 26]);
                PnlSpecification.Visible = true;
                PnlSpecification.BringToFront();
                tabControl1.Visible = false;
                if (FlexSpecification.Rows.Count == 1)
                {
                    FlexSpecification.Rows.Count = 1;
                    FlexSpecification.Rows.Count = 2;
                }
                
                 if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdSupQuot[CurrentRow, 25])))
                    {

                        String PartNo = Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]);


                        if (DtDataSpec.Rows.Count >= 1)
                        {
                            FillInnerGridSpec(DtDataSpec, "DtDataSpec");

                            if (FlexSpecification.Rows.Count == 1)
                            {
                                FlexSpecification.Rows.Count = 1;
                                FlexSpecification.Rows.Count = 2;
                            }
                        }
                        //else
                        //{
                        //     if (FlexSpecification.Rows.Count == 1)
                        //     {
                        //         FlexSpecification.Rows.Count = 1;
                        //         FlexSpecification.Rows.Count = 2;
                        //     }
                        //}
                        //else
                        //{
                        //    Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
                        //    DataTable dt = BL.SelectCustQuot("SelectQuoSpecfication1", TxtEnqNo.Text, PartNo, Category, "", "", "", "", "", "");
                        //    if (dt.Rows.Count > 0)
                        //    {
                        //        for (int i = 0; i < dt.Rows.Count; i++)
                        //        {
                        //            FlexSpecification.Rows.Count += 1;
                        //            FlexSpecification[FlexSpecification.Rows.Count-1, 1] = dt.Rows[i]["Specification"].ToString();
                        //            FlexSpecification[FlexSpecification.Rows.Count-1, 2] = dt.Rows[i]["EnquirySpecification"].ToString();
                        //        }

                        //        SW.SWRowHeaderNocomp(FlexSpecification);
                        //    }
                        //    if (FlexSpecification.Rows.Count == 1)
                        //    {
                        //        FlexSpecification.Rows.Count = 1;
                        //        FlexSpecification.Rows.Count = 2;
                        //    }
                        //}

                    }
               

                    //else
                    //{
                    //    String PartNo = Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]);
                    //    String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);

                    //    DataTable dt = BL.SelectCustQuot("SelectQuoSpecfication1", TxtEnqNo.Text, PartNo, Category, "", "", "", "", "", "");
                    //    if (dt.Rows.Count > 0)
                    //    {
                    //        for (int i = 0; i < dt.Rows.Count; i++)
                    //        {
                    //            FlexSpecification.Rows.Add();
                    //            FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                    //            FlexSpecification[i + 1, 2] = dt.Rows[i]["EnquirySpecification"].ToString();
                    //        }

                    //        SW.SWRowHeaderNocomp(FlexSpecification);
                    //    }
                    //    if (FlexSpecification.Rows.Count == 1)
                    //    {
                    //        FlexSpecification.Rows.Count = 1;
                    //        FlexSpecification.Rows.Count = 2;
                    //    }
                    //}
                }
            //}
        }
        private void FillInnerGridSpec(DataTable DataTab, String st)
        {
            int CurrentRow = FlexGrdSupQuot.Row;
            String str = null;
            FlexSpecification.Rows.Count = 1;
            str = DataTab.ToString();
            if (st == "DtDataSpec")
            {

                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtDataSpec.Rows[inti]["PartCode"].ToString() == (Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]))) &&
                        (DtDataSpec.Rows[inti]["Category"].ToString() == (Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]))))
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = DataTab.Rows[inti]["Specification"].ToString();
                        FlexSpecification[FlexSpecification.Rows.Count - 1, 2] = DataTab.Rows[inti]["EnquirySpecification"].ToString();
                        fill = true;
                        intr += 1;
                    }
                    //for (int i = 1; i < FlexSpecification.Rows.Count; i++)
                    //{

                    //    var Results = from row in DtDataSpec.AsEnumerable()
                    //                  where ((row.Field<string>("PartCode") == (Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]))) &&
                    //                  (row.Field<string>("Category") == (Convert.ToString(FlexGrdSupQuot[CurrentRow, 25])))
                    //                  &&
                    //                  (row.Field<string>("Specification") == (Convert.ToString(FlexSpecification[i, 1]))))
                    //                  select row;

                    //    DataTable Found = new DataTable();
                    //    if (Results.Any())
                    //    {
                    //        Found = Results.CopyToDataTable();
                    //    }
                    //    if (Found.Rows.Count > 0)
                    //    {
                    //        FlexSpecification[i, 2] = Found.Rows[0]["EnquirySpecification"].ToString();

                    //}
                }
            }
                   
                    //else
                    //{
                       
                    //    //int CurrentRow = FlexGrdSupQuot.RowSel;
                    //    String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
                    //    DataTable dt1 = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
                    //    if (dt1.Rows.Count > 0)
                    //    {
                    //        for (int i = 0; i < dt1.Rows.Count; i++)
                    //        {
                    //            FlexSpecification.Rows.Count += 1;
                    //            FlexSpecification[FlexSpecification.Rows.Count-1, 1] = dt1.Rows[i]["Specification"].ToString();
                    //        }

                    //        SW.SWRowHeaderNocomp(FlexSpecification);
                    //    }
              
                    //}
                    //else
                    //    if (fill == false)
                    //    {
                    //        String PartNo = Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]);
                    //        String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 23]);

                    ////        DataTable dt = BL.SelectCustQuot("SelectQuoSpecfication", TxtEnqNo.Text, PartNo, Category, "", "", "", "", "", "");
                    //        if (dt.Rows.Count > 0)
                    //        {
                    //            for (int i = 0; i < dt.Rows.Count; i++)
                    //            {
                    //                FlexSpecification.Rows.Add();
                    //                FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                    //                FlexSpecification[i + 1, 2] = dt.Rows[i]["EnquirySpecification"].ToString();
                    //            }

                    //            SW.SWRowHeaderNocomp(FlexSpecification);
                    //        }
                    //    }
                    //SW.SWRowHeaderNocomp(FlexSpecification);
                //}
            //}

        }
        private void FillInnerGrid(DataTable DataTab, string st)
        {
            try
            {
                int SelectedRow = FlexGrdSupQuot.Row;
                if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdSupQuot[SelectedRow, 2])))
                {
                    String com = TxtLocationCode.Text + TxtQuotNo.Text;
                    if (StrAction == "Update")
                    {
                        if (ChkRev.Checked == true)
                        {
                            RevGen();
                        }
                        else
                        {
                            com = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
                        }
                    }
                    string str = null;
                    str = DataTab.ToString();
                    if (st == "DtDataUpload")
                    {
                        FlexUpload.Rows.Count = 1;
                        int inti = 0;
                        int intj = 0;
                        intj = DataTab.Rows.Count;
                        int intr = 0;
                        intr = 0;
                        for (inti = 0; inti <= intj - 1; inti++)
                        {
                            if (
                                (DtDataUpload.Rows[inti]["PartCode"].ToString() == Convert.ToString(FlexGrdSupQuot[SelectedRow, 2]))
                               )
                            {
                                FlexUpload.Rows.Count += 1;
                                FlexUpload[FlexUpload.Rows.Count - 1, 0] = Convert.ToString(DataTab.Rows[inti]["DrawingNo"]);
                                FlexUpload[FlexUpload.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["Path"]);
                                FlexUpload[FlexUpload.Rows.Count - 1, 2] = Convert.ToString(DataTab.Rows[inti]["DrawingRevisionNo"]);
                                if (Convert.ToString(DataTab.Rows[inti]["CreatedDate"]) != "")
                                {
                                    FlexUpload[FlexUpload.Rows.Count - 1, 3] = Convert.ToDateTime(DataTab.Rows[inti]["CreatedDate"]).ToString("dd/MM/yyyy");
                                }
                                else
                                {
                                    FlexUpload[FlexUpload.Rows.Count - 1, 3] = "";
                                }
                                FlexUpload[FlexUpload.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DrawingOwner"]);
                                FlexUpload[FlexUpload.Rows.Count - 1, 5] = Convert.ToString(DataTab.Rows[inti]["DrawingBy"]);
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
                int SelectedRow = FlexGrdSupQuot.Row;
                String com = TxtLocationCode.Text + TxtQuotNo.Text;
                if (StrAction == "Update")
                {
                    if (ChkRev.Checked == true)
                    {
                        RevGen();
                    }
                    else
                    {
                        com = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
                    }
                }
                //string DCNo = Convert.ToString(TxtLocationCode.Text + TxtQuotNo.Text.Trim());
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        string PartCode = Convert.ToString(FlexGrdSupQuot[SelectedRow, 2]);
                        if ((
                            DtDataUpload.Rows[j - 1]["PartCode"].ToString() == PartCode
                           ))
                        {
                            DtDataUpload.Rows.Remove(DtDataUpload.Rows[j - 1]);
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
   
        //*enabled false* //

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

        private void CmbPageSize_SelectedIndexChanged(object sender, EventArgs e)
        {
            CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
            this.CurrentPageIndex = 1;
            Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
            if (this.TotalPage > 0)
            {
                TxtPageNo.Text = "1";
            }

            FillGrid("FillGrid1");
            TxtPageNo_Validated("", e);
            BtnShow.Focus();
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void FlexGrdSupQuot_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (CostEstimationNo != "" && CostEstimationNo != null)
            {
                if (FlexGrdSupQuot.ColSel == 1)
                {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                    {
                        if (BtnSubmit.Text != "&Approve")
                        {
                            Callsearch("QuotationPart");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
            }
            if (FlexGrdSupQuot.ColSel == 11)
            {
                if (BtnSubmit.Text != "&Approve")
                {
                    Callsearch("GSTPER1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
            if (FlexGrdSupQuot.ColSel == 25)
            {
                if (BtnSubmit.Text != "&Approve")
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlexGrdSupQuot_LeaveCell(object sender, EventArgs e)
        {
            //CalTotal();
            CalTotal();
            if (FlexGrdSupQuot.ColSel == 11)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void TxtSLocationName_Enter(object sender, EventArgs e)
        {
            //if (TxtSLocationName.Text == "Press F1 For Choose")
            //{
            //    TxtSLocationName.Text = "";
            //    TxtSLocationName.ForeColor = Color.Gray;

            //}
        }

        private void TxtSLocationName_Leave(object sender, EventArgs e)
        {
            //if (TxtSLocationName.Text.Length == 0)
            //{
            //    TxtSLocationName.Text = "Press F1 For Choose";
            //    TxtSLocationName.ForeColor = Color.Gray;
            //}
        }

        private void TxtSSupplierName_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSSupplierName_Leave(object sender, EventArgs e)
        {

        }


        private void Emt()
        {
            if (TxtSQuotNo.Text == "Press F1 For Choose")
            {
                TxtSQuotNo.Text = "";
            }
            if (TxtSCustomerName.Text == "Press F1 For Choose")
            {
                TxtSCustomerName.Text = "";
            }
            if (TxtSEnquiryNo.Text == "Press F1 For Choose")
            {
                TxtSEnquiryNo.Text = "";
            }
            if (TxtSCustomerCode.Text == "Press F1 For Choose")
            {
                TxtSCustomerCode.Text = "";
            }


        }

        private void sShow()
        {
            if (TxtSQuotNo.Text == "")
            {
                TxtSQuotNo.ForeColor = Color.Gray;
                TxtSQuotNo.Text = "Press F1 For Choose";
                this.TxtSQuotNo.Leave += new System.EventHandler(this.TxtSQuotNo_Leave);
                this.TxtSQuotNo.Enter += new System.EventHandler(this.TxtSQuotNo_Enter);
            }
            if (TxtSCustomerName.Text == "")
            {
                TxtSCustomerName.ForeColor = Color.Gray;
                TxtSCustomerName.Text = "Press F1 For Choose";
                this.TxtSCustomerName.Leave += new System.EventHandler(this.TxtSSupplierName_Leave);
                this.TxtSCustomerName.Enter += new System.EventHandler(this.TxtSSupplierName_Enter);
            }
            if (TxtSEnquiryNo.Text == "")
            {
                TxtSEnquiryNo.ForeColor = Color.Gray;
                TxtSEnquiryNo.Text = "Press F1 For Choose";
                this.TxtSEnquiryNo.Leave += new System.EventHandler(this.TxtSEnquiryNo_Leave);
                this.TxtSEnquiryNo.Enter += new System.EventHandler(this.TxtSEnquiryNo_Enter);
            }
        }

        private void TxtSLocationName_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Filter3");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            FrmV.ShowDialog(this);
        }

        private void TxtSSupplierName_DoubleClick(object sender, EventArgs e)
        {

        }

        private void TxtSLocationName_KeyDown(object sender, KeyEventArgs e)
        {

        }
        private void TxtSLocationName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void TxtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void TxtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {

        }

        private void BtnGet_Click(object sender, EventArgs e)
        {
            Emt();
            FillGrid("Get");
            sShow();
        }
        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();
            FlexGrdQuotEnq.Rows.Count = 1;
            if (Event == "Process")
            {
                // Filldt = BL.SelectSupQuot("Process", TxtSQuotNo.Text,TxtSSupplierCode.Text,TxtSLocationCode.Text, TxtFrom.Text, TxtTo.Text, MdlAuto.StrAccYear, "","");
            }
            else
            {
                Filldt = BL.SelectSupQuot("FillGrid1", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            }

            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdQuotEnq.Rows.Add();
                    FlexGrdQuotEnq[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FlexGrdQuotEnq[i + 1, 1] = Filldt.Rows[i]["QuotationNo"].ToString();
                    FlexGrdQuotEnq[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["QuotationDate"]).ToString("dd/MM/yyyy");
                    FlexGrdQuotEnq[i + 1, 3] = Filldt.Rows[i]["EnquiryNo"].ToString();
                    FlexGrdQuotEnq[i + 1, 4] = Filldt.Rows[i]["SupplierCode"].ToString();
                    FlexGrdQuotEnq[i + 1, 5] = Filldt.Rows[i]["SupplierName"].ToString();
                    FlexGrdQuotEnq[i + 1, 6] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdQuotEnq[i + 1, 7] = Filldt.Rows[i]["LocationName"].ToString();
                }
            }
        }
        public void DisplaySpecificationTable(string QuotationNo)
        {

            DtDataSpec = BL.SelectCustQuot("SelectQuoEditSpec", QuotationNo, "", "", "", "", "", "", "", "");
        }

        private void FlexGrdSuppQuotEnq_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdQuotEnq.MouseRow > 0)
                {
                    int selectedRow = FlexGrdQuotEnq.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]) != "")
                        {
                            if (FlexGrdQuotEnq.ColSel == 7)
                            {
                              //  FrmSupQuot_Activated("", e);
                                SW.SetFunctionalrights("Marketing", "Customer Quotation");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                ChkRev.Visible = true;
                                String SLocCode = SW.SWGet_Name("LocationCode", "Tbl_QuotationHd", "QuotationNo", sp);
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtQuotNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                                TxtAccYear.Text = sps[1];
                                DisplayHeaderTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]), Convert.ToString(FlexGrdQuotEnq[selectedRow, 3]));
                                DisplayDtAdditionalTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplayDtTermsTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplayDtUploadTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplayDtTestingTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplayDtCertificateTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplaySpecificationTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]));
                                DisplayDocTable(Convert.ToString(FlexGrdQuotEnq[selectedRow, 1])); 
                                SW.SWFormButtonStatus(this, "Update");
                                TblCtrlSuppQuot.SelectedTab = Add;
                                //TxtPreparedby.Text = MdlAuto.StrUserName;
                                TxtQuotNo.Focus();
                                //CalTotal();
                                CalTotal();
                                FlexGrdQuotEnq.Col = 1;
                                Digit();
                            }
                            else if (FlexGrdQuotEnq.ColSel == 8)
                            {
                                SW.SetFunctionalrights("Marketing", "Customer Quotation");
                                FlexGrdQuotEnq.Col = 1;
                                string QuotationNo = Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]);
                                string TblQuotationNo = SW.SWGet_Name("QuotationNo", "Tbl_QuotationHd", "QuotationNo", QuotationNo);
                                if (QuotationNo == TblQuotationNo)
                                {
                                    if (SW.ChkReverseData("This Quotation No", "Tbl_CustPo1Hd", "QuotationNo", Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]), "", "", "Work Order"))
                                    {
                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.SelectCustQuot("Delete", Convert.ToString(FlexGrdQuotEnq[selectedRow, 1]), "", "", "", "", MdlAuto.StrUserName, "", "", "");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                FillGrid("FillGrid1");
                                                StrAction = "Save";
                                                SW.SWFormButtonStatus(this, "Save");
                                                this.CurrentPageIndex = 1;
                                                TxtPageNo.Text = CurrentPageIndex.ToString();
                                                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                                CmbPageSize.SelectedIndex = 1;
                                                CmbPageSize.SelectedIndex = 0;
                                                FillGrid("FillGrid1");
                                                if (FlexGrdQuotEnq.Rows.Count > 1)
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = true;
                                                }
                                                ChkRev.Visible = false;
                                            }
                                            else
                                            {
                                                MessageBox.Show("Error Result :" + StrDeleteErrorResult.ToString());
                                            }
                                        }
                                    }
                                }
                                else
                                {
                                    MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                    FillGrid("FillGrid1");
                                    StrAction = "Save";
                                    SW.SWFormButtonStatus(this, "Save");
                                    this.CurrentPageIndex = 1;
                                    TxtPageNo.Text = CurrentPageIndex.ToString();
                                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                                    CmbPageSize.SelectedIndex = 1;
                                    CmbPageSize.SelectedIndex = 0;
                                    FillGrid("FillGrid1");
                                    if (FlexGrdQuotEnq.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                    }
                                    ChkRev.Visible = false;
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

        private void TxtFrom_Enter(object sender, EventArgs e)
        {
            SW.CheckDate(TxtFrom, TxtTo);
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox1, e);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox2, e);
        }

        private void FlexGrdSupQuot_SetupEditor(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            FlexGrdSupQuot.Cols[4].Editor = this.textBox1;
            FlexGrdSupQuot.Cols[6].Editor = this.textBox2;
            FlexGrdSupQuot.Cols[7].Editor = this.textBox3;
            FlexGrdSupQuot.Cols[10].Editor = this.textBox4;
            FlexGrdSupQuot.Cols[11].Editor = this.textBox5;
            FlexGrdSupQuot.Cols[13].Editor = this.textBox6;
            FlexGrdSupQuot.Cols[14].Editor = this.textBox7;
            FlexGrdSupQuot.Cols[15].Editor = this.textBox8;
            FlexGrdSupQuot.Cols[16].Editor = this.textBox9;
            FlexGrdSupQuot.Cols[17].Editor = this.textBox10;
            FlexGrdSupQuot.Cols[19].Editor = this.textBox11;
            FlexGrdSupQuot.Cols[18].Editor = this.textBox12;
            FlexGrdSupQuot.Cols[26].Editor = this.CmpType;
            
        }

        private void TxtQuotRefDate_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDelivery_Enter(object sender, EventArgs e)
        {
            TxtDelivery.SelectAll();
        }

        private void TxtInsurance_Enter(object sender, EventArgs e)
        {
            TxtInsurance.SelectAll();
        }

        //calculate amount and total
        //private void CalTotal()
        //{

        //    try
        //    {
        //        Digit();
        //        Stringcheck();
        //        Double _Qty, TotEDAmt, TotSalesTax, TotSerTax, _Rate, _Amount = 0.00, _TotalAmt, _PFPer, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00, _SerTaxper, _SerTaxAmt = 0.00, _PFAmt = 0.00, _TotTaxAmt = 0.00, _GrdTotalAmt = 0.00;
        //        _TotalAmt = 0;
        //        Double OverTaxAmt = 0.00, OverPackAmt = 0.00, OverTotAmt = 0.00, InsAmt = 0.00, DelAmt = 0.00;
        //        TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;


        //        for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
        //        {
        //            _Qty = Convert.ToDouble(FlexGrdSupQuot[i + 1, 4]);
        //            _Rate = Convert.ToDouble(FlexGrdSupQuot[i + 1, 6]);
        //            _Amount = Convert.ToDouble(_Qty * _Rate);
        //            FlexGrdSupQuot[i + 1, 7] = Convert.ToDouble(_Amount);
        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 15]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 15]) != "")
        //            {
        //                _PFPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 15]);
        //                if (_PFPer > 100)
        //                {
        //                    MessageBox.Show("Packing & Forwarding Percentage Should Not Be Greater Than 100");
        //                    FlexGrdSupQuot[i + 1, 15] = "0.00";
        //                }
        //                else
        //                {
        //                    _PFAmt = ((_PFPer) / 100) * _Qty * _Rate;
        //                    FlexGrdSupQuot[i + 1, 16] = Convert.ToString(_PFAmt);
        //                }
        //            }

        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 8]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 8]) != "")
        //            {
        //                _EdPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
        //                if (_EdPer > 100)
        //                {
        //                    MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
        //                    FlexGrdSupQuot[i + 1, 8] = "0.00";
        //                }
        //                else
        //                {
        //                    _EdAmt = _EdPer * ((_Amount + _PFAmt) / 100);
        //                    FlexGrdSupQuot[i + 1, 9] = Convert.ToString(_EdAmt);
        //                }
        //            }
        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 11]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 11]) != "")
        //            {
        //                _TaxPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 11]);
        //                if (_TaxPer > 100)
        //                {
        //                    MessageBox.Show("Tax Percentage Should Not Be Greater Than 100");
        //                    FlexGrdSupQuot[i + 1, 11] = "0.00";
        //                }
        //                else
        //                {
        //                    _TaxAmt = _TaxPer * ((_Amount + _PFAmt + _EdAmt) / 100);
        //                    FlexGrdSupQuot[i + 1, 12] = Convert.ToString(_TaxAmt);
        //                }
        //            }
        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 13]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 13]) != "")
        //            {
        //                _SerTaxper = Convert.ToDouble(FlexGrdSupQuot[i + 1, 13]);
        //                if (_SerTaxper > 100)
        //                {
        //                    MessageBox.Show("Service Tax Percentage Should Not Be Greater Than 100");
        //                    FlexGrdSupQuot[i + 1, 13] = "0.00";
        //                }
        //                else
        //                {
        //                    _SerTaxAmt = _SerTaxper * ((_Amount) / 100);
        //                    FlexGrdSupQuot[i + 1, 14] = Convert.ToString(_SerTaxAmt);
        //                }
        //            }

        //            _GrdTotalAmt = _Amount + _EdAmt + _TaxAmt + _SerTaxAmt + _PFAmt;
        //            _TotTaxAmt = _EdAmt + _TaxAmt + _SerTaxAmt;
        //            FlexGrdSupQuot[i + 1, 17] = Convert.ToString(_GrdTotalAmt);

        //            FlexGrdSupQuot[i + 1, 7] = Convert.ToDouble(_Amount);
        //            _TotalAmt = _TotalAmt + _Amount;
        //            OverTaxAmt = OverTaxAmt + _TotTaxAmt;
        //            OverPackAmt = OverPackAmt + _PFAmt;
        //            TotEDAmt = TotEDAmt + _EdAmt;
        //            TotSalesTax = TotSalesTax + _TaxAmt;
        //            TotSerTax = TotSerTax + _SerTaxAmt;

        //        }
        //        TxtPackAmt.Text = OverPackAmt.ToString();
        //        TxtSGST.Text = Convert.ToString(TotEDAmt);
        //        TxtIGST.Text = Convert.ToString(TotSalesTax);
        //        TxtUTGST.Text = Convert.ToString(TotSerTax);
        //        TxtSubTotal.Text = _TotalAmt.ToString();
        //        TxtTotTaxAmt.Text = OverTaxAmt.ToString();
        //        TxtPackAmt.Text = OverPackAmt.ToString();
        //        OverTotAmt = _TotalAmt + OverTaxAmt + OverPackAmt;

        //        if (TxtDisPer.Text != "")
        //        {
        //            Double DisPer = Convert.ToDouble(TxtDisPer.Text);
        //            Double DisAmt = DisPer * ((Convert.ToDouble(OverTotAmt)) / 100);
        //            TxtDisAmt.Text = Convert.ToString(Math.Round(DisAmt, 2));
        //            OverTotAmt = OverTotAmt - DisAmt;
        //        }
        //        if (Convert.ToString(TxtInsurance.Text) == null || Convert.ToString(TxtInsurance.Text) == "")
        //        {
        //            if (Convert.ToString(TxtDelivery.Text) == null || Convert.ToString(TxtDelivery.Text) == "")
        //            {
        //                TxtTotal.Text = Convert.ToString(Math.Round((OverTotAmt), 2));
        //            }
        //        }
        //        if (Convert.ToString(TxtInsurance.Text) != null || Convert.ToString(TxtInsurance.Text) != "")
        //        {
        //            InsAmt = Convert.ToDouble(TxtInsurance.Text);
        //            TxtTotal.Text = Convert.ToString(InsAmt + OverTotAmt);
        //            if (Convert.ToString(TxtDelivery.Text) != null || Convert.ToString(TxtDelivery.Text) != "")
        //            {
        //                DelAmt = Convert.ToDouble(TxtDelivery.Text);
        //                TxtTotal.Text = Convert.ToString(Math.Round((DelAmt + InsAmt + OverTotAmt), 2));
        //            }
        //        }
        //        if (Convert.ToString(TxtInsurance.Text) == null || Convert.ToString(TxtInsurance.Text) == "")
        //        {
        //            if (Convert.ToString(TxtDelivery.Text) != null || Convert.ToString(TxtDelivery.Text) != "")
        //            {
        //                DelAmt = Convert.ToDouble(TxtDelivery.Text);
        //                TxtTotal.Text = Convert.ToString(Math.Round((DelAmt + OverTotAmt), 2));
        //            }
        //        }
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }

        //}

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 4]) == "")
                {
                    FlexGrdSupQuot[i + 1, 4] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 6]) == "")
                {
                    FlexGrdSupQuot[i + 1, 6] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 10]) == "")
                {
                    FlexGrdSupQuot[i + 1, 10] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 13]) == "")
                {
                    FlexGrdSupQuot[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 15]) == "")
                {
                    FlexGrdSupQuot[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 17]) == "")
                {
                    FlexGrdSupQuot[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 18]) == "")
                {
                    FlexGrdSupQuot[i + 1, 18] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 19]) == "")
                {
                    FlexGrdSupQuot[i + 1, 19] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 20]) == "")
                {
                    FlexGrdSupQuot[i + 1, 20] = "0.00";
                }
                if (Convert.ToString(FlexGrdSupQuot[i + 1, 22]) == "")
                {
                    FlexGrdSupQuot[i + 1, 22] = "0.00";
                }
            }
            for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
            {
                for (int k = 4; k < FlexAdditionalCharges.Cols.Count - 1; k++)
                {
                    if (k != 5 && k != 23 && k != 24)
                    {
                        if (Convert.ToString(FlexAdditionalCharges[i + 1, k]) == "")
                        {
                            FlexAdditionalCharges[i + 1, k] = "0.00";
                        }
                    }
                }
            }
        }

        private void CalTotalAdditional()
        {

            try
            {
                Digit();
                Stringcheck();
                Double _Qty1, TotEDAmt1, TotSalesTax1, TotSerTax1, _Rate1, _Amount1 = 0.00, _TotalAmt1,
                    _EdPer1, _EdAmt1 = 0.00,  _TaxAmt1 = 0.00, _SerTaxAmt1 = 0.00, _PFAmt1 = 0.00,
                    _TotTaxAmt1 = 0.00, OtherCost1 = 0.00, TotalOtherCost1 = 0.00;
                _TotalAmt1 = 0;
                Double OverTaxAmt1 = 0.00, OverPackAmt1 = 0.00;
                TotEDAmt1 = 0.00; TotSalesTax1 = 0.00; TotSerTax1 = 0.00;
                Double
                _ForwardingAmt1 = 0.00, _OverForwardingAmt1 = 0.00;
                _TotalAmt1 = 0; TotEDAmt1 = 0.00; TotSalesTax1 = 0.00; TotSerTax1 = 0.00;
                Double  CBCessAmt1 = 0.00, TotalCBCessAmt1 = 0.00, DisAmount1 = 0.00;
                Double _GridAmount1, _TotAmt1, AmsAmt1;
                _TotAmt1 = 0; AmsAmt1 = 0;
                Double GST11 = 0.00, GST12= 0.00, _Tax1 = 0.00, CGST1 = 0.00, SGST1 = 0.00, IGST1 = 0.00, UTGST1 = 0.00, GSTTOT1 = 0.00;


                for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
                {
                    _Qty1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 4]);
                    _Rate1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 6]);
                    OtherCost1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 8]);
                    TotalOtherCost1 = TotalOtherCost1 + OtherCost1;
                    _Amount1 = Convert.ToDouble(_Qty1 * _Rate1);
                    FlexAdditionalCharges[i + 1, 7] = Convert.ToDouble(_Amount1);
                    _GridAmount1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 7]);
                    _TotAmt1 = _TotAmt1 + _GridAmount1;

                   
                    if (Convert.ToString(FlexAdditionalCharges[i + 1, 9]) != null || Convert.ToString(FlexAdditionalCharges[i + 1, 9]) != "")
                    {
                        _EdPer1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                        if (_EdPer1 > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            FlexAdditionalCharges[i + 1, 9] = "0.00";
                        }
                        else
                        {
                            if (LState == VState)
                            {
                                GST12 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]) / 2;
                                GST11 = 0.00;
                            }
                            else
                            {
                                GST12 = 0.00;
                                GST11 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                            }

                            // _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            //_EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt) / 100);
                            //FlexAdditionalCharges[i + 1, 22] = _EdAmt.ToString("0.00");
                        }
                    }
                    else
                    {
                        GST12 = 0.00;
                        GST11 = 0.00;
                    }


                    FlexAdditionalCharges[i + 1, 10] = GST12;
                    FlexAdditionalCharges[i + 1, 12] = GST12;
                    FlexAdditionalCharges[i + 1, 14] = GST11;
                    FlexAdditionalCharges[i + 1, 11] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100).ToString("0.00");
                    FlexAdditionalCharges[i + 1, 13] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100).ToString("0.00");
                    FlexAdditionalCharges[i + 1, 15] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST11) / 100).ToString("0.00");
                    CGST1 = CGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100;
                    SGST1 = SGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100;
                    IGST1 = IGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST11) / 100;
                    UTGST1 = 0.00;

                    _Tax1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 11]) + Convert.ToDouble(FlexAdditionalCharges[i + 1, 13]) + Convert.ToDouble(FlexAdditionalCharges[i + 1, 15]) ;


                    _TotTaxAmt1 = (_Amount1 - DisAmount1) + _EdAmt1 + _TaxAmt1 + _SerTaxAmt1 + _PFAmt1 + _ForwardingAmt1 + AmsAmt1 + CBCessAmt1 + _Tax1 + OtherCost1;
                    FlexAdditionalCharges[i + 1, 18] = _TotTaxAmt1.ToString("0.00");
                    GSTTOT1 = GSTTOT1 + _Tax1;
                    TotEDAmt1 = TotEDAmt1 + _EdAmt1;
                    TotSalesTax1 = TotSalesTax1 + _TaxAmt1;
                    TotSerTax1 = TotSerTax1 + _SerTaxAmt1;
                    _TotalAmt1= _TotalAmt1 + _Amount1 + AmsAmt1;
                    OverTaxAmt1 = OverTaxAmt1 + _TotTaxAmt1;
                    OverPackAmt1 = OverPackAmt1 + _PFAmt1;

                    _OverForwardingAmt1 += _ForwardingAmt1;
                    TotalCBCessAmt1 += CBCessAmt1;

                }
                //GrdTax.Rows.Count = 1;
                //if (CGST > 0.00)
                //{
                //    GrdTax.Rows.Add();
                //    GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
                //    GrdTax[GrdTax.Rows.Count - 1, 2] = CGST.ToString("0.00");
                //    TxtCGST.Text = (Math.Round(CGST)).ToString("0.00");

                //}
                //if (SGST > 0.00)
                //{
                //    GrdTax.Rows.Add();
                //    GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
                //    GrdTax[GrdTax.Rows.Count - 1, 2] = SGST.ToString("0.00");
                //    TxtSGST.Text = (Math.Round(SGST)).ToString("0.00");
                //}
                //if (IGST > 0.00)
                //{
                //    GrdTax.Rows.Add();
                //    GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
                //    GrdTax[GrdTax.Rows.Count - 1, 2] = IGST.ToString("0.00");
                //    TxtIGST.Text = (Math.Round(IGST)).ToString("0.00");
                //}
                //if (UTGST > 0.00)
                //{
                //    GrdTax.Rows.Add();
                //    GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
                //    GrdTax[GrdTax.Rows.Count - 1, 2] = UTGST.ToString("0.00");
                //    TxtUTGST.Text = (Math.Round(UTGST)).ToString("0.00");
                //}
                //SW.SWRowHeaderNocomp(GrdTax);
                //TxtTotTaxAmt.Text = (Math.Round(CGST1) + Math.Round(SGST1) + Math.Round(IGST1) + Math.Round(UTGST1)).ToString("0.00");
                TxtSubTotal.Text = Math.Round(_TotAmt1, 0).ToString("0.00");
                TxtOtherCost.Text = (TotalOtherCost1).ToString("0.00");
                //TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
                //// AssVal = _TotAmt + TotAmsAmt;
                //AssVal = (_TotAmt + TotAmsAmt) - Convert.ToDouble(TxtDisAmt.Text);
                //TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
                //String a = _TotalAmt1.ToString("0.00");

                //TxtTaxTotal.Text = OverTaxAmt.ToString("0.00");
                //TxtEdAmt.Text = TotEDAmt.ToString("0.00");
                //TxtTaxAmt.Text = TotSalesTax.ToString("0.00");
                //TxtSerTaxAmt.Text = TotSerTax.ToString("0.00");
                TxtPackAmt.Text = OverPackAmt1.ToString("0.00");
                TxtDelivery.Text = _OverForwardingAmt1.ToString("0.00");
                Double NetAmt1;
                //NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtTotTaxAmt.Text) + Convert.ToDouble(TxtPackAmt.Text));
                NetAmt1 = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtTotTaxAmt.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtAdditionalCharges.Text)+
                    Convert.ToDouble(TxtDelivery.Text) + Convert.ToDouble(TxtOtherCost.Text)) - Convert.ToDouble(TxtDisAmt.Text);
                TxtTotal.Text = Math.Round(NetAmt1, 2).ToString("0.00");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }

        private void CalTotal()
        {

            try
            {
                Digit();
                Stringcheck();
                Double _Qty, TotEDAmt, TotSalesTax, TotSerTax, _Rate, _Amount = 0.00, _TotalAmt, _PFPer, _DisPer, __DisAmount,
                    _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00, _SerTaxper, _SerTaxAmt = 0.00, _PFAmt = 0.00, 
                    _TotTaxAmt = 0.00, OtherCost=0.00,TotalOtherCost=0.00,_GrdTotalAmt = 0.00;
                _TotalAmt = 0;
                Double OverTaxAmt = 0.00, OverPackAmt = 0.00, OverTotAmt = 0.00, InsAmt = 0.00, DelAmt = 0.00;
                TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
                Double 
                _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00;
                _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
                Double CBCessPer = 0.00, CBCessAmt = 0.00, TotalCBCessAmt = 0.00, DisAmount = 0.00;
                Double _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
                _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
                Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00;


                Double _Qty1, TotEDAmt1, TotSalesTax1, TotSerTax1, _Rate1, _Amount1 = 0.00, _TotalAmt1,
               _EdPer1, _EdAmt1 = 0.00, _TaxAmt1 = 0.00, _SerTaxAmt1 = 0.00, _PFAmt1 = 0.00,
               _TotTaxAmt1 = 0.00, OtherCost1 = 0.00, TotalOtherCost1 = 0.00;
                _TotalAmt1 = 0;
                Double OverTaxAmt1 = 0.00, OverPackAmt1 = 0.00;
                TotEDAmt1 = 0.00; TotSalesTax1 = 0.00; TotSerTax1 = 0.00;
                Double
                _ForwardingAmt1 = 0.00, _OverForwardingAmt1 = 0.00;
                _TotalAmt1 = 0; TotEDAmt1 = 0.00; TotSalesTax1 = 0.00; TotSerTax1 = 0.00;
                Double CBCessAmt1 = 0.00, TotalCBCessAmt1 = 0.00, DisAmount1 = 0.00;
                Double _GridAmount1, _TotAmt1, AmsAmt1;
                _TotAmt1 = 0; AmsAmt1 = 0;
                Double GST11 = 0.00, GST12 = 0.00, _Tax1 = 0.00, CGST1 = 0.00, SGST1 = 0.00,
                    IGST1 = 0.00, UTGST1 = 0.00, GSTTOT1 = 0.00; __DisAmount = 0.00; Double addTax = 0.00;


                for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
                {
                    _Qty = Convert.ToDouble(FlexGrdSupQuot[i + 1, 4]);
                    _Rate = Convert.ToDouble(FlexGrdSupQuot[i + 1, 6]);
                    if (Convert.ToString(FlexGrdSupQuot[i + 1, 10]) !="")
                    {
                        OtherCost = Convert.ToDouble(FlexGrdSupQuot[i + 1, 10]);
                    }
                    else
                    {
                        OtherCost = 0.00;
                    }
                    if (Convert.ToString(FlexGrdSupQuot[i + 1, 8]) != "")
                    {

                        _DisPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
                    }
                    else
                    {
                        _DisPer = 0.00;
                    }
                    TotalOtherCost = TotalOtherCost + OtherCost;
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    FlexGrdSupQuot[i + 1, 7] = Convert.ToDouble(_Amount);
                    _GridAmount = Convert.ToDouble(FlexGrdSupQuot[i + 1, 7]);
                    _TotAmt = _TotAmt + _GridAmount;

                    //if (TxtDisPer.Text != "" && TxtDisPer.Text != "0.00")
                    //{
                    //    if (Convert.ToDouble(TxtDisPer.Text) > 0)
                    //    {
                    //        if (Convert.ToDouble(TxtDisAmt.Text) > 0)
                    //        {
                    //            DisAmount = Convert.ToDouble(TxtDisPer.Text) * ((_Amount) / 100);
                    //        }
                    //        else
                    //        {
                    //            DisAmount = 0;

                    //        }
                    //    }
                    //}
                    //else
                    //{


                        DisAmount = _Amount * (_DisPer / 100);
                        FlexGrdSupQuot[i + 1, 9] = Math.Round(DisAmount, 2);
                   // }

                 

                 if (Convert.ToString(FlexGrdSupQuot[i + 1, 20]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 20]) != "")
                    {
                        _PFPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 20]);
                        _PFAmt = _PFPer * (_Qty);
                        FlexGrdSupQuot[i + 1, 21] = _PFAmt.ToString("0.00");
                    }
                    if (Convert.ToString(FlexGrdSupQuot[i + 1, 22]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 22]) != "")
                    {
                        _PFPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 22]);
                        _ForwardingAmt = _PFPer * (_Qty);
                        FlexGrdSupQuot[i + 1, 23] = _ForwardingAmt.ToString("0.00");
                    }
                    if (Convert.ToString(FlexGrdSupQuot[i + 1, 11]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 11]) != "")
                    {
                        _EdPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 11]);
                        if (_EdPer > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            FlexGrdSupQuot[i + 1, 11] = "0.00";
                        }
                        else
                        {
                            if (LState == VState)
                            {
                                GST = Convert.ToDouble(FlexGrdSupQuot[i + 1, 11]) / 2;
                                GST1 = 0.00;
                            }
                            else
                            {
                                GST = 0.00;
                                GST1 = Convert.ToDouble(FlexGrdSupQuot[i + 1, 11]);
                            }

                            // _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            //_EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt) / 100);
                            //FlexGrdSupQuot[i + 1, 22] = _EdAmt.ToString("0.00");
                        }
                    }
                    else
                    {
                        GST = 0.00;
                        GST1 = 0.00;
                    }


                    FlexGrdSupQuot[i + 1, 12] = GST;
                    FlexGrdSupQuot[i + 1, 14] = GST;
                    FlexGrdSupQuot[i + 1, 16] = GST1;
                    FlexGrdSupQuot[i + 1, 13] = ((((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100).ToString("0.00");
                    FlexGrdSupQuot[i + 1, 15] = ((((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100).ToString("0.00");
                    FlexGrdSupQuot[i + 1, 17] = ((((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST1) / 100).ToString("0.00");
                    CGST = CGST + (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100;
                    SGST = SGST + (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100;
                    IGST = IGST + (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST1) / 100;
                    UTGST = 0.00;

                    _Tax = Convert.ToDouble(FlexGrdSupQuot[i + 1, 13]) + Convert.ToDouble(FlexGrdSupQuot[i + 1, 15]) + Convert.ToDouble(FlexGrdSupQuot[i + 1, 17]) + Convert.ToDouble(FlexGrdSupQuot[i + 1, 19]);


                    _TotTaxAmt = (_Amount - DisAmount) + _EdAmt + _TaxAmt + _SerTaxAmt + _PFAmt + _ForwardingAmt + AmsAmt + CBCessAmt + _Tax + OtherCost;
                    FlexGrdSupQuot[i + 1, 24] = _TotTaxAmt.ToString("0.00");
                    GSTTOT = GSTTOT + _Tax;
                    TotEDAmt = TotEDAmt + _EdAmt;
                    TotSalesTax = TotSalesTax + _TaxAmt;
                    TotSerTax = TotSerTax + _SerTaxAmt;
                    _TotalAmt = _TotalAmt + _Amount + AmsAmt;
                    OverTaxAmt = OverTaxAmt + _Tax;
                    //OverTaxAmt = OverTaxAmt + _TotTaxAmt;
                    OverPackAmt = OverPackAmt + _PFAmt;
                    __DisAmount = __DisAmount + DisAmount;

                    _OverForwardingAmt += _ForwardingAmt;
                    TotalCBCessAmt += CBCessAmt;
                   
                }
             
           


                for (int i = 0; i < FlexAdditionalCharges.Rows.Count - 1; i++)
                {
                    _Qty1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 4]);
                    _Rate1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 6]);
                    OtherCost1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 8]);
                    TotalOtherCost1 = TotalOtherCost1 + OtherCost1;
                    _Amount1 = Convert.ToDouble(_Qty1 * _Rate1);
                    FlexAdditionalCharges[i + 1, 7] = Convert.ToDouble(_Amount1);
                    _GridAmount1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 7]);
                    _TotAmt1 = _TotAmt1 + _GridAmount1;


                    if (Convert.ToString(FlexAdditionalCharges[i + 1, 9]) != null || Convert.ToString(FlexAdditionalCharges[i + 1, 9]) != "")
                    {
                        _EdPer1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                        if (_EdPer1 > 100)
                        {
                            MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
                            FlexAdditionalCharges[i + 1, 9] = "0.00";
                        }
                        else
                        {
                            if (LState == VState)
                            {
                                GST12 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]) / 2;
                                GST11 = 0.00;
                            }
                            else
                            {
                                GST12 = 0.00;
                                GST11 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 9]);
                            }

                            // _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
                            //_EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt) / 100);
                            //FlexAdditionalCharges[i + 1, 22] = _EdAmt.ToString("0.00");
                        }
                    }
                    else
                    {
                        GST12 = 0.00;
                        GST11 = 0.00;
                    }


                    FlexAdditionalCharges[i + 1, 10] = GST12;
                    FlexAdditionalCharges[i + 1, 12] = GST12;
                    FlexAdditionalCharges[i + 1, 14] = GST11;
                    FlexAdditionalCharges[i + 1, 11] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100).ToString("0.00");
                    FlexAdditionalCharges[i + 1, 13] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100).ToString("0.00");
                    FlexAdditionalCharges[i + 1, 15] = ((((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST11) / 100).ToString("0.00");
                    CGST1 = CGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100;
                    SGST1 = SGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST12) / 100;
                    IGST1 = IGST1 + (((_Amount1 - DisAmount1) + AmsAmt1 + _PFAmt1 + _ForwardingAmt1) * GST11) / 100;
                    UTGST1 = 0.00;

                    _Tax1 = Convert.ToDouble(FlexAdditionalCharges[i + 1, 11]) + Convert.ToDouble(FlexAdditionalCharges[i + 1, 13]) + Convert.ToDouble(FlexAdditionalCharges[i + 1, 15]);


                    _TotTaxAmt1 = (_Amount1 - DisAmount1) + _EdAmt1 + _TaxAmt1 + _SerTaxAmt1 + _PFAmt1 + _ForwardingAmt1 + AmsAmt1 + CBCessAmt1 + _Tax1 + OtherCost1;
                    FlexAdditionalCharges[i + 1, 18] = _TotTaxAmt1.ToString("0.00");
                    GSTTOT1 = GSTTOT1 + _Tax1;
                    TotEDAmt1 = TotEDAmt1 + _EdAmt1;
                    TotSalesTax1 = TotSalesTax1 + _TaxAmt1;
                    TotSerTax1 = TotSerTax1 + _SerTaxAmt1;
                    _TotalAmt1 = _TotalAmt1 + _Amount1 + AmsAmt1;
                    OverTaxAmt1 = OverTaxAmt1 + _TotTaxAmt1;
                    OverPackAmt1 = OverPackAmt1 + _PFAmt1;
                    addTax = addTax + _Tax1;
                  //  TxtTotTaxAmt.Text = OverTaxAmt.ToString();
                    //TxtTotTaxAmt.Text = Convert.ToDouble(_Tax + _Tax1).ToString("0.00");
                    _OverForwardingAmt1 += _ForwardingAmt1;
                    TotalCBCessAmt1 += CBCessAmt1;

                }
             
             



                GrdTax.Rows.Count = 1;
                if (CGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(CGST + CGST1)).ToString("0.00");
                    TxtCGST.Text = (Math.Round(CGST + CGST1)).ToString("0.00");

                }
                if (SGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(SGST + SGST1)).ToString("0.00");
                    TxtSGST.Text = (Math.Round(SGST + SGST1)).ToString("0.00");
                }
                if (IGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(IGST + IGST1)).ToString("0.00");
                    TxtIGST.Text = (Math.Round(IGST + IGST1)).ToString("0.00");
                }
                if (UTGST > 0.00)
                {
                    GrdTax.Rows.Add();
                    GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
                    GrdTax[GrdTax.Rows.Count - 1, 2] = (Math.Round(UTGST + UTGST1)).ToString("0.00");
                    TxtUTGST.Text = (Math.Round(UTGST+UTGST1)).ToString("0.00");
                }
                SW.SWRowHeaderNocomp(GrdTax);






                //TxtTotTaxAmt.Text = (Math.Round(CGST1) + Math.Round(SGST1) + Math.Round(IGST1) + Math.Round(UTGST1)).ToString("0.00");
                //TxtSubTotal.Text = Math.Round(_TotAmt1, 0).ToString("0.00");
                //TxtOtherCost.Text = (TotalOtherCost1).ToString("0.00");
                //TxtPackAmt.Text = OverPackAmt1.ToString("0.00");
                //TxtDelivery.Text = _OverForwardingAmt1.ToString("0.00");
                //Double NetAmt1;
                //NetAmt1 = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtTotTaxAmt.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtDelivery.Text) + Convert.ToDouble(TxtOtherCost.Text));
                //TxtTotal.Text = Math.Round(NetAmt1, 2).ToString("0.00");

                //TxtTotTaxAmt.Text = (Math.Round(CGST) + Math.Round(SGST) + Math.Round(IGST) + Math.Round(UTGST) + Math.Round(CGST1) + Math.Round(SGST1) + Math.Round(IGST1) + Math.Round(UTGST1)).ToString("0.00");
                TxtSubTotal.Text = Math.Round((_TotAmt), 0).ToString("0.00");
               
                if (__DisAmount > 0)
                {
                    TxtDisPer.Clear();
                }
                else
                {
                    if (TxtDisPer.Text != "" && TxtDisPer.Text != "0.00")
                    {
                        if (Convert.ToDouble(TxtDisPer.Text) > 0)
                        {

                            __DisAmount = Convert.ToDouble(TxtDisPer.Text) * ((_TotAmt) / 100);

                        }
                        else
                        {
                            __DisAmount = 0;
                        }
                    }
                }

                TxtDisAmt.Text = __DisAmount.ToString("0.00");

                TxtSubTot1.Text = (_TotAmt - __DisAmount).ToString("0.00");
                TxtAdditionalCharges.Text = Math.Round((_TotAmt1), 0).ToString("0.00");
                TxtOtherCost.Text = (TotalOtherCost + TotalOtherCost1).ToString("0.00");
                TxtPackAmt.Text = Math.Round((OverPackAmt + OverPackAmt1),0).ToString("0.00");
                TxtDelivery.Text =Math.Round((_OverForwardingAmt+_OverForwardingAmt1),0).ToString("0.00");
                TxtTotTaxAmt.Text = (OverTaxAmt + addTax).ToString();
                Double NetAmt;
                NetAmt = (Convert.ToDouble(TxtSubTotal.Text) + Convert.ToDouble(TxtTotTaxAmt.Text) + Convert.ToDouble(TxtPackAmt.Text) + Convert.ToDouble(TxtAdditionalCharges.Text) +
                    Convert.ToDouble(TxtDelivery.Text) + Convert.ToDouble(TxtOtherCost.Text)) - Convert.ToDouble(TxtDisAmt.Text);
                TxtTotal.Text = Math.Round(NetAmt, 2).ToString("0.00");
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }

        }
        private void FlexGrdSupQuot_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            Stringcheck();
        }

        private void Digit()
        {
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (TxtTotTaxAmt.Text == "") TxtTotTaxAmt.Text = "0.00";
            if (TxtPackAmt.Text == "") TxtPackAmt.Text = "0.00";
            if (TxtDelivery.Text == "") TxtDelivery.Text = "0.00";
            if (TxtInsurance.Text == "") TxtInsurance.Text = "0.00";
            if (TxtAdditionalCharges.Text == "") TxtAdditionalCharges.Text = "0.00";
        }

        private void TxtPrice_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
        }

        private void TxtSalesTax_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
        }

        private void TxtPack_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
        }

        private void TxtForward_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
        }

        private void TxtEd_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
            CalTotal();
        }

        private void TxtDelivery_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
            CalTotal();
        }

        private void TxtInsurance_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
            CalTotal();
        }

        private void TxtPayment_TextChanged(object sender, EventArgs e)
        {
            //CalTotal();
            CalTotal();
        }

        private void FlexGrdSupQuot_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if ((FlexGrdSupQuot.MouseCol > 0) && (FlexGrdSupQuot.MouseRow > 0))
            {
                if (CostEstimationNo != "" && CostEstimationNo != null)
                {
                    if (FlexGrdSupQuot.ColSel == 1)
                    {
                        Callsearch("QuotationPart");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                }
                if (FlexGrdSupQuot.ColSel == 11)
                {
                    Callsearch("GSTPER1");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
                if (FlexGrdSupQuot.ColSel == 23)
                {
                    Callsearch("Category");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void Add_Click(object sender, EventArgs e)
        {

        }

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtSEnquiryNo_Enter(object sender, EventArgs e)
        {
            if (TxtSEnquiryNo.Text == "Press F1 For Choose")
            {
                TxtSEnquiryNo.Text = "";
                TxtSEnquiryNo.ForeColor = Color.Black;
            }
        }

        private void TxtSEnquiryNo_Leave(object sender, EventArgs e)
        {
            if (TxtSEnquiryNo.Text.Length == 0)
            {
                TxtSEnquiryNo.Text = "Press F1 For Choose";
                TxtSEnquiryNo.ForeColor = Color.LightGray;
            }
        }

        private void TxtSEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
            if (FlexGrdQuotEnq.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void TxtSEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }

            }

            else
            {
                e.Handled = true;
            }
        }

        private void TxtSEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            FrmV.ShowDialog(this);
        }

        private void groupBox2_Enter(object sender, EventArgs e)
        {

        }

        private void TxtSCustomerName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter3");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            FrmV.ShowDialog(this);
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
                TxtSCustomerName.ForeColor = Color.LightGray;
            }
        }

        private void TxtSCustomerName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
            if (FlexGrdQuotEnq.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void TxtSCustomerName_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                {
                    Callsearch("Filter3");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }

            }

            else
            {
                e.Handled = true;
            }
        }

        private void CmbQuotationType_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            LblHelp1.Visible = false;
        }

        private void textBox4_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox4, e);
        }

        private void textBox4_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox4);
        }

        private void textBox6_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox6, e);
        }

        private void textBox6_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox6);
        }

        private void textBox10_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox10, e);
        }

        private void textBox10_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox10);
        }

        private void textBox8_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.AllowNumeric(textBox8, e);
        }

        private void textBox8_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox8);
        }

        private void ChkRev_CheckedChanged(object sender, EventArgs e)
        {
            if (ChkRev.Checked == true)
            {
                GrpBoxRev.Visible = true;

              //int  RevIncNo = SW.SWGetMaxCode("Tbl_QuotationHd", "RevIncNo", "QuotationNo", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text);
              
                // TxtQuotNo.Text = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
                //TxtQuotNo.Text = "REV" + TmprevInc + "/" + TxtAccYear.Text;

                int count = 0;
                SqlConnection con;
                con = SW.SwotConnection();
                con.Open();
                DataSet DS = new DataSet();
                SqlDataAdapter SDA = new SqlDataAdapter("select MAX(CONVERT(numeric(18,0),RevNo)) as 'RevNo' from Tbl_QuotationHd where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "' and QuotationNo='" + TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text + "'", con);
                SDA.Fill(DS, "Tbl_QuotationHd");
                int row = DS.Tables[0].Rows.Count;
                for (int i = 0; i < row; i++)
                {
                    if (DS.Tables[0].Rows[i]["RevNo"] == DBNull.Value)
                    {
                        count = 1;
                    }
                    else
                    {
                        count = Convert.ToInt32(DS.Tables[0].Rows[i]["RevNo"].ToString());
                        count += 1;
                    }
                }
                TxtRevisionNo.Text = count.ToString();
                con.Close();
              //  txtRevDt.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");

                TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TmprevInc = Convert.ToString(string.Format("{0:D5}", TxtRevisionNo.Text));
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear());
                //TxtRevisionNo.Text = Convert.ToString(_RevIncNo);
                //TxtRevisionDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
                TxtRevInc.Text = TmprevInc;
               // TxtRevQuotNo.Text = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
                TxtRevQuotNo.Text = "REV" + TmprevInc + "/" + TxtAccYear.Text;
            }
            else
            {
                GrpBoxRev.Visible = false;
            }
        }

        private void DTP6_ValueChanged(object sender, EventArgs e)
        {
            TxtRevisionDate.Text = Convert.ToDateTime(DTP6.Text).ToString("dd/MM/yyyy");
        }

        private void DTP6_Validated(object sender, EventArgs e)
        {
            if (TxtQuotDate.Text != "")
            {
                if (SW.EntryDtChkLess("Revision Date", Convert.ToDateTime(TxtQuotDate.Text), Convert.ToDateTime(TxtRevisionDate.Text), "Quotation Date") == false)
                {
                    TxtRevisionDate.Text = "";
                }
            }
        }

        private void TxtDisPer_Validating(object sender, CancelEventArgs e)
        {
            try
            {
                if (TxtDisPer.Text != "")
                {
                    if (SW.SWPercentChk(Convert.ToDouble(TxtDisPer.Text)))
                    {
                        TxtDisPer.Text = "";
                        TxtDisPer.Focus();
                    }
                }
                //CalTotal();
                CalTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDisPer_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != 13)
                {
                    if (CmbQuotationType.Text != "")
                    {
                        if (TxtDisPer.Text != "")
                        {
                            if (SW.SWPercentChk(Convert.ToDouble(TxtDisPer.Text)))
                            {
                                TxtDisPer.Text = "";
                                TxtDisPer.Focus();
                            }
                        }
                        //CalTotal();
                        CalTotal();
                        SW.SWNumeric(Convert.ToString(TxtDisPer.Text), e);
                    }
                    else
                    {
                        e.Handled = true;
                        MessageBox.Show("Select the Quotation Type", SW.strCompanyName);
                        CmbQuotationType.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexGrdQuotEnq_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexGrdQuotEnq);
            FlexGrdQuotEnq.Select(1, 1);
        }

        private void TxtFRNo_DoubleClick(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("FR");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.Show(this);
            }
        }

        private void TxtFRNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("FR");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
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

        private void TxtFRNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((StrAction == "Save") && e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("FR");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.Show(this);
                e.Handled = true;
            }
            e.Handled = true;
        }

        private void TxtTax_TextChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            panel1.Visible = true;
            panel1.BringToFront();
            FlexUpload.Visible = true;
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                DialogResult result = openFileDialog2.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog2.FileName;
                    String filename = DialogResult.ToString();
                    txtrte1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(txtrte1.Text));
                }
            }
        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                DialogResult result = openFileDialog2.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog2.FileName;
                    String filename = DialogResult.ToString();
                    txtrte2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(txtrte2.Text));
                }
            }
        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                DialogResult result = openFileDialog2.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog2.FileName;
                    String filename = DialogResult.ToString();
                    txtrte3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(txtrte3.Text));
                }
            }
        }

        private void BtnBrowse4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                DialogResult result = openFileDialog2.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog2.FileName;
                    String filename = DialogResult.ToString();
                    txtrte4.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(txtrte4.Text));
                }
            }
        }

        private void BtnBrowse5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                DialogResult result = openFileDialog2.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog2.FileName;
                    String filename = DialogResult.ToString();
                    txtrte5.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(txtrte5.Text));
                }
            }
        }

        private void Btnpreview1_Click(object sender, EventArgs e)
        {

            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                if (Convert.ToString(txtrte1.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(txtrte1.Text));
                }
            }

        }

        private void Btnpreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                if (Convert.ToString(txtrte2.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(txtrte2.Text));
                }
            }
        }

        private void Btnpreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                if (Convert.ToString(txtrte3.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(txtrte3.Text));
                }
            }
        }

        private void Btnpreview4_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                if (Convert.ToString(txtrte4.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(txtrte4.Text));
                }
            }
        }

        private void Btnpreview5_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(TxtEnqNo.Text) != "")
            {
                if (Convert.ToString(txtrte5.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(txtrte5.Text));
                }
            }
        }

        private void button1_Click_2(object sender, EventArgs e)
        {

            for (int i = 1; i < FlexUpload.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexUpload[i, 1]);
                string item = Convert.ToString(TxtLocationCode.Text + TxtQuotNo.Text + TxtFPartCode.Text + "-" + i);
                FileCopy(Path, item);
                FlexUpload[i, 1] = Convert.ToString(UplodeFile);
            }
            //if (txtrte1.Text != "")
            //{
            //    String Path = Convert.ToString(txtrte1.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-'+ TxtAccYear.Text + "-1");
            //    FileCopy(Path, item);
            //    txtrte1.Text = Convert.ToString(UplodeFile);
            //}

            //if (txtrte2.Text != "")
            //{
            //    String Path = Convert.ToString(txtrte2.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-' + TxtAccYear.Text + "-1");
            //    FileCopy(Path, item);
            //    txtrte2.Text = Convert.ToString(UplodeFile);
            //}

            //if (txtrte3.Text != "")
            //{
            //    String Path = Convert.ToString(txtrte3.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-'+ TxtAccYear.Text + "-1");
            //    FileCopy(Path, item);
            //    txtrte3.Text = Convert.ToString(UplodeFile);
            //}

            //if (txtrte4.Text != "")
            //{
            //    String Path = Convert.ToString(txtrte4.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-' + TxtAccYear.Text + "-1");
            //    FileCopy(Path, item);
            //    txtrte4.Text = Convert.ToString(UplodeFile);
            //}

            //if (txtrte5.Text != "")
            //{
            //    String Path = Convert.ToString(txtrte5.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtEnqNo.Text + '-' + TxtAccYear.Text + "-1");
            //    FileCopy(Path, item);
            //    txtrte5.Text = Convert.ToString(UplodeFile);
            //}
            int SelectedRow = FlexGrdSupQuot.Row;
            InnerDataDel(DtDataUpload);
            DataRow DRowUpload = null;
            for (int i = 1; i < FlexUpload.Rows.Count; i++)
            {
                DRowUpload = DtDataUpload.NewRow();
                DRowUpload["QuotationNo"] = TxtLocationCode.Text + TxtQuotNo.Text;
                DRowUpload["PartCode"] =TxtFPartCode.Text;
                DRowUpload["DrawingNo"] = Convert.ToString(FlexUpload[i, 0]);
                DRowUpload["Path"] = Convert.ToString(FlexUpload[i, 1]);
                DRowUpload["DrawingRevisionNo"] = Convert.ToString(FlexUpload[i, 2]);
                if (Convert.ToString(FlexUpload[i, 3]) == "" || Convert.ToString(FlexUpload[i, 3]) == "01/01/0001 00:00:00")
                {
                    DRowUpload["CreatedDate"] = "";
                }
                else
                {
                    DRowUpload["CreatedDate"] = Convert.ToDateTime(FlexUpload[i, 3]).ToString("dd/MM/yyyy");
                   
                }
                DRowUpload["DrawingOwner"] = Convert.ToString(FlexUpload[i, 4]);
                DRowUpload["DrawingBy"] = Convert.ToString(FlexUpload[i , 5]);
                DRowUpload["SINo"] = Convert.ToInt32(i);
                DtDataUpload.Rows.Add(DRowUpload);
                DtAllocateUpload = DtDataUpload;
            }
            //if (DtAllocateUpload.Rows.Count > 0)
            //{
            //    FlexGrdSupQuot[SelectedRow, FlexGrdSupQuot.Cols.Count - 1] = DtAllocateUpload.Rows.Count + " Attachment Available"; 
            //    //LblAttachment.Visible = true;
            //    LblAttachment.Text = DtAllocateUpload.Rows.Count + " Attachment Available";
            //    LblAttachment.ForeColor = Color.Green;
            //}
            //else
            //{
            //    //LblAttachment.Visible = true;
            //    LblAttachment.Text =  "Attachment Not Available";
            //    LblAttachment.ForeColor = Color.Red;
            //}
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            panel1.Visible = false;


            //if (TxtCert1.Text != "")
            //{
            //    String Path = Convert.ToString(TxtCert1.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-1");
            //    FileCopy(Path, item);
            //    TxtCert1.Text = Convert.ToString(UplodeFile);
            //}
            //if (TxtCert2.Text != "")
            //{
            //    String Path = Convert.ToString(TxtCert2.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-2");
            //    FileCopy(Path, item);
            //    TxtCert2.Text = Convert.ToString(UplodeFile);
            //}
            //if (TxtCert3.Text != "")
            //{
            //    String Path = Convert.ToString(TxtCert3.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-3");
            //    FileCopy(Path, item);
            //    TxtCert3.Text = Convert.ToString(UplodeFile);
            //}
            //if (TxtCert4.Text != "")
            //{
            //    String Path = Convert.ToString(TxtCert4.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-4");
            //    FileCopy(Path, item);
            //    TxtCert4.Text = Convert.ToString(UplodeFile);
            //}
            //if (TxtCert5.Text != "")
            //{
            //    String Path = Convert.ToString(TxtCert5.Text);
            //    string item = Convert.ToString(TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text + "-5");
            //    FileCopy(Path, item);
            //    TxtCert5.Text = Convert.ToString(UplodeFile);
            //}
            //MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            //PnlUpload.Visible = false;
       
        }

        //private void CalTotal()
        //{
        //    try
        //    {
        //        Digit();
        //        Double _Qty, _AmorQty, _Rate, _Amount = 0.00, _TotalAmt, TotEDAmt, TotSalesTax, TotSerTax, _EdPer, _EdAmt = 0.00, _TaxPer, _TaxAmt = 0.00,
        //        _SerTaxper, _SerTaxAmt = 0.00, _PFPer = 0.00, _PFAmt = 0.00, _ForwardingAmt = 0.00, _OverForwardingAmt = 0.00, _TotTaxAmt = 0.00;
        //        _TotalAmt = 0; TotEDAmt = 0.00; TotSalesTax = 0.00; TotSerTax = 0.00;
        //        Double OverTaxAmt = 0.00, OverPackAmt = 0.00, CBCessPer = 0.00, CBCessAmt = 0.00, TotalCBCessAmt = 0.00, DisAmount = 0.00;
        //        Double _GridAmount, _TotAmt, AmsRate = 0.00, AmsAmt, TotAmsAmt, AssVal;
        //        _TotAmt = 0; AmsAmt = 0; AmsRate = 0; TotAmsAmt = 0; AssVal = 0;
        //        Double GST1 = 0.00, GST = 0.00, _TotTax = 0.00, _Tax = 0.00, _Net = 0.00, CGST = 0.00, SGST = 0.00, IGST = 0.00, UTGST = 0.00, GSTTOT = 0.00;
                
        //        for (int i = 0; i < FlexGrdSupQuot.Rows.Count - 1; i++)
        //        {
        //            _Qty = Convert.ToDouble(FlexGrdSupQuot[i + 1, 4]);
        //            _Rate = Convert.ToDouble(FlexGrdSupQuot[i + 1, 6]);
        //            _Amount = Convert.ToDouble(_Qty * _Rate);
        //            FlexGrdSupQuot[i + 1, 7] = Convert.ToDouble(_Amount);
        //            _GridAmount = Convert.ToDouble(FlexGrdSupQuot[i + 1, 7]);
        //            _TotAmt = _TotAmt + _GridAmount;
                  

        //            if (Convert.ToDouble(TxtDisPer.Text) > 0)
        //            {
        //                DisAmount = Convert.ToDouble(TxtDisPer.Text) * ((_Amount) / 100);
        //            }
        //            else
        //            {
        //                DisAmount = 0;
        //            }
        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 17]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 17]) != "")
        //            {
        //                _PFPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 17]);
        //                _PFAmt = _PFPer * (_Qty);
        //                FlexGrdSupQuot[i + 1, 18] = _PFAmt.ToString("0.00");
        //            }
        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 19]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 19]) != "")
        //            {
        //                _PFPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 19]);
        //                _ForwardingAmt = _PFPer * (_Qty);
        //                FlexGrdSupQuot[i + 1, 20] = _ForwardingAmt.ToString("0.00");
        //            }
        //            if (Convert.ToString(FlexGrdSupQuot[i + 1, 8]) != null || Convert.ToString(FlexGrdSupQuot[i + 1, 8]) != "")
        //            {
        //                _EdPer = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
        //                if (_EdPer > 100)
        //                {
        //                    MessageBox.Show("Ed Percentage Should Not Be Greater Than 100");
        //                    FlexGrdSupQuot[i + 1, 8] = "0.00";
        //                }
        //                else
        //                {
        //                    if (LState == VState)
        //                    {
        //                        GST = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]) / 2;
        //                        GST1 = 0.00;
        //                    }
        //                    else
        //                    {
        //                        GST = 0.00;
        //                        GST1 = Convert.ToDouble(FlexGrdSupQuot[i + 1, 8]);
        //                    }

        //                    // _EdAmt = _EdPer * ((_Amount + AmsAmt + _PFAmt) / 100);
        //                    //_EdAmt = _EdPer * (((_Amount - DisAmount) + AmsAmt + _PFAmt) / 100);
        //                    //FlexGrdSupQuot[i + 1, 22] = _EdAmt.ToString("0.00");
        //                }
        //            }
        //            else
        //            {
        //                GST = 0.00;
        //                GST1 = 0.00;
        //            }


        //            FlexGrdSupQuot[i + 1, 9] = GST;
        //            FlexGrdSupQuot[i + 1, 11] = GST;
        //            FlexGrdSupQuot[i + 1, 13] = GST1;
        //            FlexGrdSupQuot[i + 1, 10] = ((((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100).ToString("0.00");
        //            FlexGrdSupQuot[i + 1, 12] = ((((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100).ToString("0.00");
        //            FlexGrdSupQuot[i + 1, 14] = ((((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST1) / 100).ToString("0.00");
        //            CGST = CGST + (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100;
        //            SGST = SGST + (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST) / 100;
        //            IGST = IGST + (((_Amount - DisAmount) + AmsAmt + _PFAmt + _ForwardingAmt) * GST1) / 100;
        //            UTGST = 0.00;

        //            _Tax = Convert.ToDouble(FlexGrdSupQuot[i + 1, 23]) + Convert.ToDouble(FlexGrdSupQuot[i + 1, 25]) + Convert.ToDouble(FlexGrdSupQuot[i + 1, 27]) + Convert.ToDouble(FlexGrdSupQuot[i + 1, 29]);

                    
        //            _TotTaxAmt = (_Amount - DisAmount) + _EdAmt + _TaxAmt + _SerTaxAmt + _PFAmt + _ForwardingAmt + AmsAmt + CBCessAmt + _Tax;
        //            FlexGrdSupQuot[i + 1, 21] = _TotTaxAmt.ToString("0.00");
        //            GSTTOT = GSTTOT + _Tax;
        //            TotEDAmt = TotEDAmt + _EdAmt;
        //            TotSalesTax = TotSalesTax + _TaxAmt;
        //            TotSerTax = TotSerTax + _SerTaxAmt;
        //            _TotalAmt = _TotalAmt + _Amount + AmsAmt;
        //            OverTaxAmt = OverTaxAmt + _TotTaxAmt;
        //            OverPackAmt = OverPackAmt + _PFAmt;
        //            _OverForwardingAmt += _ForwardingAmt;
        //            TotalCBCessAmt += CBCessAmt;
        //        }
        //        GrdTax.Rows.Count = 1;
        //        if (CGST > 0.00)
        //        {
        //            GrdTax.Rows.Add();
        //            GrdTax[GrdTax.Rows.Count - 1, 1] = "CGST";
        //            GrdTax[GrdTax.Rows.Count - 1, 2] = CGST.ToString("0.00");
        //            TxtCGST.Text = (Math.Round(CGST)).ToString("0.00");

        //        }
        //        if (SGST > 0.00)
        //        {
        //            GrdTax.Rows.Add();
        //            GrdTax[GrdTax.Rows.Count - 1, 1] = "SGST";
        //            GrdTax[GrdTax.Rows.Count - 1, 2] = SGST.ToString("0.00");
        //            TxtSGST.Text = (Math.Round(SGST)).ToString("0.00");
        //        }
        //        if (IGST > 0.00)
        //        {
        //            GrdTax.Rows.Add();
        //            GrdTax[GrdTax.Rows.Count - 1, 1] = "IGST";
        //            GrdTax[GrdTax.Rows.Count - 1, 2] = IGST.ToString("0.00");
        //            TxtIGST.Text = (Math.Round(IGST)).ToString("0.00");
        //        }
        //        if (UTGST > 0.00)
        //        {
        //            GrdTax.Rows.Add();
        //            GrdTax[GrdTax.Rows.Count - 1, 1] = "UTGST";
        //            GrdTax[GrdTax.Rows.Count - 1, 2] = UTGST.ToString("0.00");
        //            TxtUTGST.Text = (Math.Round(UTGST)).ToString("0.00");
        //        }
        //        SW.SWRowHeaderNocomp(GrdTax);
        //        TxtTotTaxAmt.Text = (Math.Round(CGST) + Math.Round(SGST) + Math.Round(IGST) + Math.Round(UTGST)).ToString("0.00");
        //        TxtSubTotal.Text = Math.Round(_TotAmt, 0).ToString("0.00");
        //        //TxtAmoramt.Text = Math.Round(TotAmsAmt, 0).ToString("0.00");
        //        //// AssVal = _TotAmt + TotAmsAmt;
        //        AssVal = (_TotAmt + TotAmsAmt) - Convert.ToDouble(TxtDisAmt.Text);
        //        //TxtAssValue.Text = Math.Round(AssVal, 0).ToString("0.00");
        //        String a = _TotalAmt.ToString("0.00");
        //        //TxtTaxTotal.Text = OverTaxAmt.ToString("0.00");
        //        //TxtEdAmt.Text = TotEDAmt.ToString("0.00");
        //        //TxtTaxAmt.Text = TotSalesTax.ToString("0.00");
        //        //TxtSerTaxAmt.Text = TotSerTax.ToString("0.00");
        //        TxtPackAmt.Text = OverPackAmt.ToString("0.00");
        //        //TxtFreight.Text = _OverForwardingAmt.ToString("0.00");
        //        //TxtSBcessAmount.Text = TotalCBCessAmt.ToString("0.00");

        //        TxtPackAmt.Text = OverPackAmt.ToString();
        //        TxtSGST.Text = Convert.ToString(TotEDAmt);
        //        TxtIGST.Text = Convert.ToString(TotSalesTax);
        //        TxtUTGST.Text = Convert.ToString(TotSerTax);
        //        TxtSubTotal.Text = _TotalAmt.ToString();
        //        TxtTotTaxAmt.Text = OverTaxAmt.ToString();
        //        TxtPackAmt.Text = OverPackAmt.ToString();
                
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(ex.Message.ToString());
        //    }
        //}
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                  DataSet DS = new DataSet();
                DS = BL.Salessettingscreen("Selecthd", "");
                int row = DS.Tables[0].Rows.Count;
                if (row > 0)
                {
                    if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInsNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = MdlAuto.IMAGEPATH;
                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());
                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;
                            string ExsitFile = MdlAuto.IMAGEPATH + fileName + "." + sps.Last();
                            string File = Path.GetFileName(ExsitFile);

                            if (File == fileName + "." + sps.Last())
                            {
                                try
                                {
                                    System.IO.File.Delete(ExsitFile);
                                }
                                catch (IOException iox)
                                {
                                    Console.WriteLine(iox.Message);
                                }
                            }
                            System.IO.File.Copy(sourceFile, destFile, true);
                        }
                    }
                    else
                    {
                        if (Convert.ToString(filepath) != "")
                        {
                            //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                            string sp = filepath;
                            string[] sps;
                            sps = sp.Split(".".ToCharArray());
                            string fileName = Item;
                            fileName = fileName.Replace("/", "-");

                            string sourcePath = filepath;
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustQuotInspection";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustQuotInspection\\" + fileName + "." + sps.Last();
                            string File = Path.GetFileName(ExsitFile);

                            //if (File == fileName + "." + sps.Last())
                            //{
                            //    try
                            //    {
                            //        System.IO.File.Delete(ExsitFile);
                            //    }
                            //    catch (IOException iox)
                            //    {
                            //        Console.WriteLine(iox.Message);
                            //    }
                            //}
                            System.IO.File.Copy(sourceFile, destFile, true);
                        }
                    }
                }
                else
                {
                    if (Convert.ToString(filepath) != "")
                    {
                        //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                        string sp = filepath;
                        string[] sps;
                        sps = sp.Split(".".ToCharArray());
                        string fileName = Item;
                        fileName = fileName.Replace("/", "-");

                        string sourcePath = filepath;
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustQuotInspection";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustQuotInspection\\" + fileName + "." + sps.Last();
                        string File = Path.GetFileName(ExsitFile);

                        //if (File == fileName + "." + sps.Last())
                        //{
                        //    try
                        //    {
                        //        System.IO.File.Delete(ExsitFile);
                        //    }
                        //    catch (IOException iox)
                        //    {
                        //        Console.WriteLine(iox.Message);
                        //    }
                        //}
                        System.IO.File.Copy(sourceFile, destFile, true);
                    }
                }
            }
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        private void txtrte5_TextChanged(object sender, EventArgs e)
        {

        }

        private void btncncl_Click(object sender, EventArgs e)
        {
           // button1.Visible = false;
            panel1.Visible = false;
            panel1.SendToBack();
            FlexUpload.Visible = false;
            //if (DtAllocateUpload.Rows.Count > 0)
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = DtAllocateUpload.Rows.Count + " Attachment Available";
            //    LblAttachment.ForeColor = Color.Green;
            //}
            //else
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = "Attachment Not Available";
            //    LblAttachment.ForeColor = Color.Red;
            //}
        }

        private void FlexAdditionalCharges_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (TxtEnqNo.Text != "")
                {
                    if (FlexAdditionalCharges.ColSel == 2)
                    {
                        Callsearch("PARTENQUIRY");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.Show(this);
                    }
                    if (FlexAdditionalCharges.ColSel == 9)
                    {
                        Callsearch("GSTPER");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                }
                else
                {
                    MessageBox.Show("Select EnquiryNo", SW.strCompanyName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxTerms_KeyDown(object sender, KeyEventArgs e)
        {
        }

        private void FlexUpload_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexUpload.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexUpload);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexUpload);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexUpload, FlexUpload.Cols.Count, 13);
            }
            //SW.SWRowHeaderNocomp(FlexUpload);
        }

        private void FlexUpload_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexUpload.Row;
            if (FlexUpload.ColSel == 6)
            {
                if (Convert.ToString(TxtEnqNo.Text) != "")
                {
                    DialogResult result = openFileDialog2.ShowDialog();
                    if (result == DialogResult.OK)
                    {
                        string file = openFileDialog2.FileName;
                        String filename = DialogResult.ToString();
                        FlexUpload[selectedRow, 1] = file;
                        FileExtension = Path.GetExtension(Convert.ToString(FlexUpload[selectedRow, 1]));
                    }
                }
            }
            if (FlexUpload.ColSel == 7)
            {
                if (Convert.ToString(TxtEnqNo.Text) != "")
                {
                    if (Convert.ToString(FlexUpload[selectedRow, 1]) != "")
                    {
                          DataSet DS = new DataSet();
                         DS = BL.Salessettingscreen("Selecthd", "");
                           int row = DS.Tables[0].Rows.Count;
                           if (row > 0)
                           {
                               if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                               {
                                   string PAth = Convert.ToString(FlexUpload[selectedRow, 1]);
                                   string targetURL = "http:" + PAth;
                                   System.Diagnostics.Process.Start(targetURL);
                               }
                               else
                               {

                                   System.Diagnostics.Process.Start(Convert.ToString(FlexUpload[selectedRow, 1]));
                               }
                           }
                           else
                           {
                               System.Diagnostics.Process.Start(Convert.ToString(FlexUpload[selectedRow, 1]));
                           }
                    }
                }
            }
        }

        private void FlexAdditionalCharges_AfterEdit(object sender, RowColEventArgs e)
        {
            Stringcheck();
        }

        private void FlexAdditionalCharges_Click(object sender, EventArgs e)
        {
            CalTotal();
        }

        private void FlexAdditionalCharges_Enter(object sender, EventArgs e)
        {
            if (FlexAdditionalCharges.ColSel == 7 || FlexAdditionalCharges.ColSel == 8)
            {
                //CalTotal();
                CalTotal();
            }
        }

        private void FlexAdditionalCharges_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                //if (CostEstimationNo != "" && CostEstimationNo != null)
                //{
                    if (FlexAdditionalCharges.ColSel == 2)
                    {
                        Callsearch("PARTENQUIRY");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                    if (FlexAdditionalCharges.ColSel == 9)
                    {
                        Callsearch("GSTPER");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                //}
            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexAdditionalCharges.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexAdditionalCharges);
                    SW.SWRowHeaderNocomp(FlexAdditionalCharges);
                }
            }
            if (FlexAdditionalCharges.ColSel == 8)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = FlexAdditionalCharges.RowSel;
                    int Col = FlexAdditionalCharges.ColSel;

                    FlexAdditionalCharges.Clear(ClearFlags.Content, Row, Col);

                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexAdditionalCharges);
                SW.SWRowHeaderNocomp(FlexAdditionalCharges);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexAdditionalCharges, FlexAdditionalCharges.Cols.Count, 13);
            }
        }

        private void FlexAdditionalCharges_KeyDownEdit(object sender, KeyEditEventArgs e)
        {

        }

        private void FlexAdditionalCharges_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (FlexAdditionalCharges.ColSel == 2)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("PARTENQUIRY");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
            if (FlexAdditionalCharges.ColSel == 9)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("GSTPER");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlexAdditionalCharges_KeyUp(object sender, KeyEventArgs e)
        {
            CalTotal();
        }

        private void FlexAdditionalCharges_Leave(object sender, EventArgs e)
        {
            CalTotal();
            LblHlp.Visible = false;
            LblInsert.Visible = false;
            LblDelete.Visible = false;
        }

        private void FlexAdditionalCharges_LeaveCell(object sender, EventArgs e)
        {
            CalTotal();
            if (FlexAdditionalCharges.ColSel == 9 || FlexAdditionalCharges.ColSel == 2)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void FlxTerms_KeyDown_1(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (FlxTerms.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxTerms);
                    SW.SWRowHeaderNocomp(FlxTerms);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxTerms);
                SW.SWRowHeaderNocomp(FlxTerms);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxTerms, FlxTerms.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxTerms);
            if (FlexAdditionalCharges.ColSel == 9 && FlexAdditionalCharges.ColSel == 2)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void FlxCertification_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;

            //}
            //if ((int)e.KeyCode == keyCode)
            //{
            //    if (FlxCertification.ColSel == 1)
            //    {
            //        Callsearch("CertificationList");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            //        FrmV.ShowDialog(this);
            //    }

            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (FlxCertification.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(FlxCertification);
            //        SW.SWRowHeaderNocomp(FlxCertification);
            //    }
            //}
            //if (FlxCertification.ColSel == 8)
            //{
            //    if (e.KeyCode == Keys.Delete)
            //    {
            //        int Row = FlxCertification.RowSel;
            //        int Col = FlxCertification.ColSel;
            //        FlxCertification.Clear(ClearFlags.Content, Row, Col);
            //    }
            //}

            //else if (e.KeyCode == Keys.F3)
            //{
            //    SW.C1RowInsert(FlxCertification);
            //    SW.SWRowHeaderNocomp(FlxCertification);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(FlxCertification, FlxCertification.Cols.Count, 13);
            //}
        }

        private void FlexTesting_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlexTesting.ColSel == 1)
                {
                    Callsearch("TestingList");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }

            }
            if (e.KeyCode == Keys.F2)
            {
                if (FlexTesting.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexTesting);
                    SW.SWRowHeaderNocomp(FlexTesting);
                }
            }
            if (FlexTesting.ColSel == 8)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = FlexTesting.RowSel;
                    int Col = FlexTesting.ColSel;
                    FlexTesting.Clear(ClearFlags.Content, Row, Col);
                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexTesting);
                SW.SWRowHeaderNocomp(FlexTesting);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexTesting, FlexTesting.Cols.Count, 13);
            }
        }

        private void FlxCertification_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (FlxCertification.ColSel == 1)
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("CertificationList");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            //        FrmV.ShowDialog(this);
            //    }
            //}
        }

        private void FlexTesting_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlexTesting.ColSel == 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("TestingList");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlxCertification_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //try
            //{

            //    if (FlxCertification.ColSel == 1)
            //    {
            //        Callsearch("CertificationList");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
            //        FrmV.Show(this);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void FlexTesting_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexTesting.ColSel == 1)
                {
                    Callsearch("TestingList");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.Show(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlxTerms_KeyDown_2(object sender, KeyEventArgs e)
        {
             int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
              }
              if ((int)e.KeyCode == keyCode)
              {
                  //if (FlxTerms.ColSel == 1)
                  //{
                  //    Callsearch("Terms");
                  //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                  //    FrmV.ShowDialog(this);
                  //}
              }
            if (e.KeyCode == Keys.F2)
            {
                if (FlxTerms.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxTerms);
                    SW.SWRowHeaderNocomp(FlxTerms);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxTerms);
                SW.SWRowHeaderNocomp(FlxTerms);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxTerms, FlxTerms.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxTerms);
        }

        private void FlexGrdSupQuot_EnterCell(object sender, EventArgs e)
        {
            if (FlexGrdSupQuot.ColSel == 9)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void FlexAdditionalCharges_EnterCell(object sender, EventArgs e)
        {
            if (FlexAdditionalCharges.ColSel == 9 || FlexAdditionalCharges.ColSel == 2)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void FlxCertification_EnterCell(object sender, EventArgs e)
        {
            //if (FlxCertification.ColSel == 1)
            //{
            //    LblHlp.Visible = true;
            //    LblInsert.Visible = true;
            //    LblDelete.Visible = true;
            //}
            //else
            //{
            //    LblHlp.Visible = false;
            //    LblInsert.Visible = false;
            //    LblDelete.Visible = false;
            //}
        }

        private void FlxCertification_LeaveCell(object sender, EventArgs e)
        {

        }

        private void FlexTesting_EnterCell(object sender, EventArgs e)
        {
            if (FlexTesting.ColSel == 1)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void FlexTesting_LeaveCell(object sender, EventArgs e)
        {
            if (FlexTesting.ColSel == 1)
            {
                LblHlp.Visible = true;
                LblInsert.Visible = true;
                LblDelete.Visible = true;
            }
            else
            {
                LblHlp.Visible = false;
                LblInsert.Visible = false;
                LblDelete.Visible = false;
            }
        }

        private void FlxCertification_Leave(object sender, EventArgs e)
        {
            //LblHlp.Visible = false;
            //LblInsert.Visible = false;
            //LblDelete.Visible = false;
        }

        private void FlexTesting_Leave(object sender, EventArgs e)
        {
            LblHlp.Visible = false;
            LblInsert.Visible = false;
            LblDelete.Visible = false;
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbStatus.Text == "Regretted")
            {
                LblReason.Visible = true;
                TxtReason.Visible = true;
            }
            else
            {
                LblReason.Visible = false;
                TxtReason.Visible = false;
            }
        }

        private void panel1_Paint(object sender, PaintEventArgs e)
        {

        }
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlexGrdSupQuot.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string DCNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                        //string PlanNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                        string Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
                        string PartCode = Convert.ToString(FlexGrdSupQuot[CurrentRow, 2]);

                        if ((DtDataSpec.Rows[j - 1]["PartCode"].ToString() == PartCode & DtDataSpec.Rows[j - 1]["Category"].ToString() == Category))
                        {
                            DtDataSpec.Rows.Remove(DtDataSpec.Rows[j - 1]);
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
        private void BtnOkSpec_Click(object sender, EventArgs e)
        {
            int CurrentRow = FlexGrdSupQuot.RowSel;
            InnerDataDel1(DtDataSpec);
            DataRow DRowSpec = null;
            for (int j = 1; j < FlexSpecification.Rows.Count; j++)
            {
                if (Convert.ToString(FlexSpecification[j, 2]) != "")
                {
                    DRowSpec = DtDataSpec.NewRow();
                    DRowSpec["QuotationNo"] = TxtLocationCode.Text + TxtQuotNo.Text + "/" + TxtAccYear.Text;
                    DRowSpec["PartCode"] = TxtPartCode1.Text;
                    DRowSpec["Category"] = TxtCategory.Text;
                    DRowSpec["CategoryType"] = TxtInnerCateogryType.Text;
                    DRowSpec["Specification"] = Convert.ToString(FlexSpecification[j, 1]);
                    DRowSpec["EnquirySpecification"] = Convert.ToString(FlexSpecification[j, 2]);
                    DRowSpec["SINO"] = Convert.ToInt32(j);
                    DRowSpec["RowNo"] = Convert.ToInt32(FlexGrdSupQuot.RowSel);
                    DtDataSpec.Rows.Add(DRowSpec);
                    DtAllocateSpec = DtDataSpec;
                }
            }
            tabControl1.Visible = true;
            PnlSpecification.Visible = false;
            PnlSpecification.SendToBack();
        }

        private void BtnCancelSpec_Click(object sender, EventArgs e)
        {
            tabControl1.Visible = true;
            PnlSpecification.Visible = false;
            FlexSpecification.Rows.Count = 1;
            PnlSpecification.SendToBack();
        }

        private void FlexSpecification_KeyDown(object sender, KeyEventArgs e)
        {
            
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
            }
            if ((int)e.KeyCode == keyCode)
            {
                if (FlexSpecification.ColSel == 1)
                {
                    Callsearch("Spec");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
                
               
            }
            if (e.KeyCode == Keys.F2)
            {
                int selectedRow = FlexSpecification.Row;
                if (FlexSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexSpecification);
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
            }
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexSpecification.RowSel;
                int Col = FlexSpecification.ColSel;

                FlexSpecification.Clear(ClearFlags.Content, Row, Col);
            }

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexSpecification);
                SW.SWRowHeaderNocomp(FlexSpecification);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexSpecification, FlexSpecification.Cols.Count, 13);
            }
        }

        private void FlexSpecification_Enter(object sender, EventArgs e)
        {
            label42.Visible = true;
            label43.Visible = true;
        }

        private void FlexSpecification_Leave(object sender, EventArgs e)
        {
            label42.Visible = false;
            label43.Visible = false;
        }

        private void FlexGrdSupQuot_ChangeUICues(object sender, UICuesEventArgs e)
        {

        }

        private void C1FlexDocument_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (C1FlexDocument.Rows.Count > 1)
                {
                    SW.C1RowDelete(C1FlexDocument);
                    SW.SWRowHeaderNocomp(C1FlexDocument);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(C1FlexDocument);
                SW.SWRowHeaderNocomp(C1FlexDocument);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(C1FlexDocument, C1FlexDocument.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(C1FlexDocument);
        }

        private void TblCtrlSuppQuot_Selected(object sender, TabControlEventArgs e)
        {

        }

        private void PivTaxview_Click(object sender, EventArgs e)
        {
            if (GrdTax.Visible == false)
            {
                GrdTax.Visible = true;
            }
            else
            {
                GrdTax.Visible = false;
            }
        }

        private void FlexGrdSupQuot_DoubleClick(object sender, EventArgs e)
        {
            
                if (CostEstimationNo != "" && CostEstimationNo != null)
                {
                    if (FlexGrdSupQuot.ColSel == 1)
                    {
                        if (BtnSubmit.Text != "&Approve")
                        {
                            Callsearch("QuotationPart");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                if (FlexGrdSupQuot.ColSel == 11)
                {
                    if (BtnSubmit.Text != "&Approve")
                    {
                        Callsearch("GSTPER1");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                }
                if (FlexGrdSupQuot.ColSel == 25)
                {
                    if (BtnSubmit.Text != "&Approve")
                    {
                        Callsearch("Category");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                    }
                }
            
        }

        private void FlxTerms_DoubleClick(object sender, EventArgs e)
        {
            if (FlxTerms.ColSel == 1)
            {
                if (BtnSubmit.Text != "&Approve")
                {
                    Callsearch("Terms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlxTerms_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlxTerms.ColSel == 1)
            {
                if (BtnSubmit.Text != "&Approve")
                {
                    Callsearch("Terms");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void LinkPrevious_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            if (TxtCustomerCode.Text != "")
            {
                DataTable dt = new DataTable();
                dt = BL.SelectCustQuot("SelectPreviousTerms", TxtCustomerCode.Text, "", "", "", "", "", "", "", "");
                int row = dt.Rows.Count;
                FlxTerms.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlxTerms.Rows.Add();
                        FlxTerms[FlxTerms.Rows.Count - 1, 2] = Convert.ToString(dt.Rows[i]["Terms"]);
                    }
                    SW.SWRowHeaderNocomp(FlxTerms);
                }
                else
                {
                    MessageBox.Show("Terms and Conditions not done this Customer");
                    FlxTerms.Rows.Count = 1;
                    FlxTerms.Rows.Count = 2;
                }
            }
            else
            {
                MessageBox.Show("Customer Code Should not empty");
            }
        }

        private void FlexSpecification_DoubleClick(object sender, EventArgs e)
        {
            if (FlexSpecification.ColSel == 1)
            {
                if (BtnSubmit.Text != "&Approve")
                {
                    Callsearch("Spec");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void FlexSpecification_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (FlexSpecification.ColSel == 1)
            {
                if (BtnSubmit.Text != "&Approve")
                {
                    Callsearch("Spec");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                    FrmV.ShowDialog(this);
                }
            }
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            FlexSpecification.Rows.Count = 1;
            int CurrentRow = FlexGrdSupQuot.RowSel;
            //String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 25]);
            //String ITemcode = Convert.ToString(FlexGrdSupQuot[CurrentRow-1, 2]);
            String Category = Convert.ToString(FlexGrdSupQuot[CurrentRow, 26]);

            if (DtDataSpec.Rows.Count >= 1)
            {

                //for (int j = 0; j < FlexGrdSupQuot.Rows.Count - 2; j++)
                //{
                //    String ITemcode = Convert.ToString(FlexGrdSupQuot[j + 1, 2]);



                var Results = (from row in DtDataSpec.AsEnumerable()
                               where ((row.Field<string>("CategoryType") == Convert.ToString(Category)))
                               select (row)).Distinct();

                    DataTable Found = new DataTable();
                DataTable distinctValues = new DataTable();
                    if (Results.Any())
                    {
                        Found = Results.CopyToDataTable();
                        
                        //DataView view = new DataView(Found);
                        //distinctValues = view.ToTable(true, "Specification", "EnquirySpecification");

                    }
                    DataTable dtq = new DataTable();
                    dtq = BL.SelectCustQuotNew("Insert", Found);
                    if (dtq.Rows.Count > 0)
                    {
                        for (int i = 0; i < dtq.Rows.Count; i++)
                        {
                            FlexSpecification.Rows.Count += 1;
                            FlexSpecification[FlexSpecification.Rows.Count - 1, 1] = dtq.Rows[i]["Specification"].ToString();
                            FlexSpecification[FlexSpecification.Rows.Count - 1, 2] = dtq.Rows[i]["EnquirySpecification"].ToString();
                            // i += 1;
                        }


                    }
                }

            //}

            else
            {
                if (FlexSpecification.Rows.Count == 1)
                {
                    FlexSpecification.Rows.Count = 1;
                    FlexSpecification.Rows.Count = 2;
                }
            }
        }

        private void FlexGrdSupQuot_ClientSizeChanged(object sender, EventArgs e)
        {

        }

        private void cmbApprovalStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            //if (cmbApprovalStatus.Text == "Modified")
            //{
            //    lblModifiedReason.Visible = true;
            //    TxtmodifiedReason.Visible = true;
            //}
            //else
            //{
            //    lblModifiedReason.Visible = false;
            //    TxtmodifiedReason.Visible = false;
            //}
        }

        private void TxtRemarks_TextChanged(object sender, EventArgs e)
        {

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox1.Text != "Domestic")
            {
                groupBox5.Visible = true;
                label49.Visible = true;
                label50.Visible = true;
                label51.Visible = true;
                txtCurrencyCode.Visible = true;
                    txtCurrencyName.Visible = true;
                    txtCurrencyValue.Visible = true;
            }
            else
            {
                groupBox5.Visible = false;
                label49.Visible = false;
                label50.Visible = false;
                label51.Visible = false;
                txtCurrencyCode.Visible = false;
                txtCurrencyName.Visible = false;
                txtCurrencyValue.Visible = false;
            }
        }

        private void txtCurrencyCode_DoubleClick(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            if (BtnSubmit.Text != "&Approve")
            {
                Callsearch("Currency");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                FrmV.Show(this);
            }
            //}
        }

        private void txtCurrencyCode_KeyDown(object sender, KeyEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        if (BtnSubmit.Text != "&Approve")
                        {
                            Callsearch("Currency");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                            FrmV.ShowDialog(this);
                        }
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            //}
        }

        private void txtCurrencyCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
               if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    if (BtnSubmit.Text != "&Approve")
                    {
                        Callsearch("Currency");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Quotation");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
                e.Handled = true;
            //}
        }

        private void GrpBoxRev_Enter(object sender, EventArgs e)
        {

        }

        private void label47_Click(object sender, EventArgs e)
        {

        }

        private void TxtMobile_TextChanged(object sender, EventArgs e)
        {

        }

        private void DtpDue_ValueChanged(object sender, EventArgs e)
        {

        }

        private void TxtDueDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void label30_Click(object sender, EventArgs e)
        {

        }

        private void TxtRevInc_TextChanged(object sender, EventArgs e)
        {

        }

        private void LblCustName_Click(object sender, EventArgs e)
        {

        }

        private void TxtCustomerName_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtQuotDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtCustEnqDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtKindAttn_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtEnqDate_TextChanged(object sender, EventArgs e)
        {

        }

        private void label34_Click(object sender, EventArgs e)
        {

        }

        private void label35_Click(object sender, EventArgs e)
        {

        }

        private void label39_Click(object sender, EventArgs e)
        {

        }

        private void label41_Click(object sender, EventArgs e)
        {

        }

        private void PnlSpecification_Paint(object sender, PaintEventArgs e)
        {

        }

        private void button2_Click(object sender, EventArgs e)
        {
            cmbApprovalStatus.Text = "Modified";
            AFlag = "M";
            if (TxtmodifiedReason.Text == "")
            {
                MessageBox.Show("Clarification Remarks Should not be empty", CompanyName);
                return;
            }
            if (button2.Text == "&Modified")
            {

                StrAction = "Approve";

                if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    ChangeRecord(StrAction);
                }
            }
           
        }

        private void button2_Leave(object sender, EventArgs e)
        {
            //lblModifiedReason.Visible = false;
            //TxtmodifiedReason.Visible = false;
        }

        private void FlexSpecification_Click(object sender, EventArgs e)
        {
             //FlexSpecification.Focus();
             //   FlexSpecification.SelectionMode = C1.WPF.FlexGrid.SelectionMode.Row;
             //   FlexSpecification.Select(1, 0, 1, FlexSpecification.Col["2"].Count - 1, true);
        }

        private void FlexSpecification_SetupEditor(object sender, RowColEventArgs e)
        {
            FlexSpecification.Cols[2].Editor = this.RichTextspecValue;
        }

        private void TxtDisPer_Enter(object sender, EventArgs e)
        {

        }

        private void TxtDisPer_Leave(object sender, EventArgs e)
        {

        }

       

    }
}
     
 
      
       
     

       

     
      

       
  

        
       
   