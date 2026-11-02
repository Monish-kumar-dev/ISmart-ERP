using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.IO;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;
using System.Data.SqlClient;

namespace SWOT_MFG
{
    public partial class FrmFeasibilityReviewRep : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        String EnquiryNo = "";
        String StrAction, StrErrorResult, TmpInc, ErrorResult;
        int IncNo;
        int _intIncNo;
        DataTable dt = new DataTable();
        DataSet dt1 = new DataSet();
        SqlConnection con;
        SqlCommand cmd;
        SqlDataReader TheReader;
        String FilePath = "";
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataRow DRow7;
        String UplodeFile = "";
        string FileExtension = "";
        String EmployeeCode = "";
        String EmployeeName = "";
            String EnquiryNOQ, locationCodeQ, EnqDateQ, CustomerCodeQ, CustEnquiryNoQ, ETypeQ = "";

        int ColorCount;
        DataTable DtData8 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
            String EnquiryNO, locationCode, EnqDate, CustomerCode, CustEnquiryNo, EType = "";
        DataTable DtAllocate = new DataTable();
        //DataTable DtData2 = new DataTable();
        DataRow DRow8;
        int Feasibility = 0;
        ////DataRow DRow2;
        String data = "0";

        public FrmFeasibilityReviewRep(string EnquiryNo = "", string Locationcode = "", string EnqDate = "", string CustomerCode = "", string CustEnquiryNo = "", string EType ="")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);

            if (!String.IsNullOrEmpty(EnquiryNo))
            {
                MdlAuto.EnqDasdBDFeasibility = 1;
                if (MdlAuto.EnqDasdBDFeasibility == 1)
                {
                    BtnSubmit.Enabled = true;
                    TxtAEnquiryNo.Text = EnquiryNo;
                    label50.Visible = true;
                    CmbSaveOption.Visible = true;
                    label51.Visible = true;
                    TxtLocationCode.Text = Locationcode;
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", "Locationcode");
                    TxtEnqNo.Text = SW.SWGet_Name("CustEnquiryNo", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                    TxtEnqDt.Text = EnqDate;
                    TxtCustomerCode.Text = CustomerCode;
                    TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                    CboEType.Text = EType;

                    DtData7.Columns.Add(new DataColumn("InnEnquiryNo", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnEnquiryDate", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnPartCode", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnPartName", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("DocNo", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("DocName", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("DocUpload", typeof(String)));
                    DataTable dtNew = BL.selectNPDFR("ViewAllNew", TxtAEnquiryNo.Text, "", "", "");
                    int rowNew = dtNew.Rows.Count;
                    if (rowNew > 0)
                    {
                        DtData7 = dtNew.Copy();
                    }
                    data = "1";

                }
            }
            else
            {
                MdlAuto.EnqDasdBDFeasibility = 0;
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


        private void FrmFR_Load(object sender, EventArgs e)
        {
            try
            {
                GrdFill();

                //GrdFill1();
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                //AutoGen();
                //FillGrid();
                CodeGen();
                TxtLocationCode.Focus();
                SW.SetFunctionalrights("Marketing", "Feasibility Review");
           
                //SW.SWRowHeaderNo(GrdFeasibilityRev);
                //BtnPreview.Enabled = false;

                if (data != "1")
                {
                    DtData7.Columns.Add(new DataColumn("InnEnquiryNo", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnEnquiryDate", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnPartCode", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("InnPartName", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("DocNo", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("DocName", typeof(String)));
                    DtData7.Columns.Add(new DataColumn("DocUpload", typeof(String)));
                }
                    DtData8.Columns.Add(new DataColumn("Description", typeof(string)));
                    DtData8.Columns.Add(new DataColumn("Requirement", typeof(string)));

                    DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    DtData.Columns.Add(new DataColumn("Description", typeof(string)));
                    DtData.Columns.Add(new DataColumn("Requirement", typeof(string)));
                    DtData.Columns.Add(new DataColumn("Availability", typeof(string)));
                    DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
                    DtData.Columns.Add(new DataColumn("SINO", typeof(int)));


                    DtData2.Columns.Add(new DataColumn("EntryNo", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("ProcessesIdentified", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("EquipmentReq", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("Available", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("Remarks", typeof(string)));
                    DtData2.Columns.Add(new DataColumn("SINO", typeof(int)));
                
                 Feasibility = 0;
                SW.SWRowHeaderNoComp(GrdItemsReq);

                BtnSubmit.Enabled = true;
                   
                //GrdFeasibilityRev.ColumnHeadersDefaultCellStyle.BackColor = Color.BlueViolet;
                //GrdFeasibilityRev.ColumnHeadersDefaultCellStyle.BackColor = Color.BlueViolet;
                //GrdFeasibilityRev.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
                //GrdFeasibilityRev.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
                //GrdFeasibilityRev.EnableHeadersVisualStyles = false;

            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                //BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmFR_FormClosing(object sender, FormClosingEventArgs e)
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
                //e.Cancel = true;
                // BtnCancel_Click("Cancel", e);
                //SW.SWFormButtonStatus(this, "Exit");
                SW.SetFunctionalrights("Marketing", "Feasibility Review");
                e.Cancel = true;
                SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                // BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_Feasibility", "IncNo", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                TxtEntryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                TmpInc = Convert.ToString(String.Format("{0:D5}", _intIncNo));
                TxtEntryNo.Text = TmpInc.ToString();
                TxtEntryDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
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
        DataTable DtData = new DataTable();
        DataRow DRow = null;
        DataTable DtData2 = new DataTable();
        DataRow DRow2 = null;

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            SW.SetFunctionalrights("Marketing", "Feasibility Review");

            DataTable DtInsert = new DataTable();

            DataTable DtData1 = new DataTable();
            //DataTable DtData2 = new DataTable();
            DataTable DtData3 = new DataTable();
            DataTable DtData4 = new DataTable();
            DataTable DtData5 = new DataTable();
            DataTable DtData6 = new DataTable();
            DataTable DtAllocate = new DataTable();
            DataTable DtAllocate1 = new DataTable();
            DataTable DtAllocate2 = new DataTable();
            DataTable DtAllocate3 = new DataTable();
            DataTable DtAllocate4 = new DataTable();
            DataTable DtAllocate5 = new DataTable();
            DataTable DtAllocate6 = new DataTable();
            String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;

            DataRow DRow1 = null;
            //DataRow DRow2 = null;
            DataRow DRow3 = null;
            DataRow DRow4 = null;
            DataRow DRow5 = null;
            DataRow DRow6 = null;
            //DRow["EntryNo"] = Convert.ToString(TxtEntryNo.Text);
            DtData.Rows.Clear();
            DtData2.Rows.Clear();
            //if(
            for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
            {
                //if (Convert.ToString(GrdItemsReq[i + 1, 3]) =="Yes")
                //{
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = Convert.ToString(com);
                    DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
                    DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);
                    DRow["Availability"] = Convert.ToString(GrdItemsReq[i + 1, 3]);
                    DRow["Remarks"] = Convert.ToString(GrdItemsReq[i + 1, 4]);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                //}
            }

            String sChkDefault;
            if (CheckFeasibilty.Checked == true)
            {
                sChkDefault = "Yes";
            }
            else
            {
                sChkDefault = "No";
            }




         
            DtAllocate7 = DtData7;

            DtInsert = BL.InsertNPDFR(TxtLocationCode.Text, com.ToString(), TxtAccYear.Text, TxtCustomerCode.Text, TxtPartNo.Text, TxtOrder.Text, TxtMonthSch.Text, TxtOverAll.Text,
                sChkDefault, TxtPartName.Text, TxtEnqNo.Text, TxtEnqDt.Text, TmpInc, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,
                DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, DtAllocate5, DtAllocate6, CboEType.Text, 
                TxtAEnquiryNo.Text, DtAllocate7, TxtPreparedBy.Text, TxtApprovedBy.Text,TxtClarificationRemarks.Text,CmbSaveOption.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (CmbSaveOption.Text == "Save Only")
                {

                    this.Close();

                    //FrmCustomerQuot CustomerQuot = new FrmCustomerQuot();
                    //CustomerQuot.Show();
                    DtData.Rows.Clear();
                    DtData7.Rows.Clear();
                    SW.SWCntrlsClear(this);
                    CheckFeasibilty.Checked = false;
                    GrdItemsReq.Rows.Count = 1;
                    GrdItemsReq.Rows.Count = 2;
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    TxtLocationCode.Focus();
                    FillGrid();
                    TxtOverAll.Clear();
                    LblAttachment.Visible = false;
                    LabFeasibility.Visible = false;
                    ColorCount = -1;
                    Feasibility = 0;
                    CodeGen();
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    MdlAuto.EnqDasdBDFeasibility = 0;
                }
                else if (CmbSaveOption.Text == "Save & Prepare Quotation")
                {
                    this.Close();
                    CmbSaveOption.Text = "Save & Prepare Quotation";
                    String Option = "";
                    Option = TxtAEnquiryNo.Text;

                    DataTable PD = new DataTable();
                    PD = BL.SelectEnquiryDashboardRpt(Option, MdlAuto.StrAccYearNew, "PendingLoaded","");
                    if (PD.Rows.Count > 0)
                    {
                        DataTable Dg = new DataTable();
                        Dg = BL.SelectEnquiryDashboardRpt(Option, MdlAuto.StrAccYearNew, "EnquiryLoad","");
                        if (Dg.Rows.Count > 0)
                        {
                            CmbSaveOption.Enabled = false;
                            TxtAEnquiryNo.Text = Dg.Rows[0]["EnquiryNo"].ToString();
                            TxtLocationCode.Text = Dg.Rows[0]["LocationCode"].ToString();
                            TxtEnqDt.Text = Dg.Rows[0]["EnquiryDate"].ToString();
                            TxtCustomerCode.Text = Dg.Rows[0]["CustomerCode"].ToString();
                            TxtEnqNo.Text = Dg.Rows[0]["CustEnquiryNo"].ToString();
                            CboEType.Text = Dg.Rows[0]["EType"].ToString();
                            TxtPartNo.Clear();
                            TxtPartName.Clear();
                            DtData.Rows.Clear();
                            DtData7.Rows.Clear();
                            CheckFeasibilty.Checked = false;
                            GrdItemsReq.Rows.Count = 1;
                            GrdItemsReq.Rows.Count = 2;
                            LblAttachment.Visible = false;
                            LabFeasibility.Visible = false;
                            ColorCount = -1;
                            Feasibility = 0;
                            CodeGen();
                            TxtPreparedBy.Text = MdlAuto.StrUserName;


                        }

                    }
                    else
                    {
                        DataTable Dg = new DataTable();
                        Dg = BL.SelectEnquiryDashboardRpt(Option, MdlAuto.StrAccYearNew, "EnquiryLoad","");
                        if (Dg.Rows.Count > 0)
                        {
                            EnquiryNO = Dg.Rows[0]["EnquiryNo"].ToString();
                            locationCode = Dg.Rows[0]["LocationCode"].ToString();
                            EnqDate = Dg.Rows[0]["EnquiryDate"].ToString();
                            CustomerCode = Dg.Rows[0]["CustomerCode"].ToString();
                            CustEnquiryNo = Dg.Rows[0]["CustEnquiryNo"].ToString();
                            CustEnquiryNo = Dg.Rows[0]["CustEnquiryNo"].ToString();
                            EType = Dg.Rows[0]["EType"].ToString();
                            MdlAuto.EnqDasdBDFeasibility = 1;
                            FrmCustomerQuot FeasibilityReview = new FrmCustomerQuot("",EnquiryNO, locationCode, EnqDate, CustomerCode, CustEnquiryNo, EType);
                            FeasibilityReview.Dock = DockStyle.None;
                            FeasibilityReview.Location = new Point(1, 0);
                            FeasibilityReview.StartPosition = FormStartPosition.CenterScreen;
                            FeasibilityReview.Show();
                            FeasibilityReview.BringToFront();
                        }
                    }

                  

                }
                else
                {
                DtData.Rows.Clear();
                DtData7.Rows.Clear();
                SW.SWCntrlsClear(this);
                CheckFeasibilty.Checked = false;
                GrdItemsReq.Rows.Count = 1;
                GrdItemsReq.Rows.Count = 2;
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                TxtOverAll.Clear();
                LblAttachment.Visible = false;
                LabFeasibility.Visible = false;
                ColorCount = -1;
                Feasibility = 0;
                CodeGen();
                TxtPreparedBy.Text = MdlAuto.StrUserName;
                MdlAuto.EnqDasdBDFeasibility = 0;
                }

               

            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            //FGrdManufacturing.Rows.Count = 1;

            Filldt = BL.selectNPDFR("Fill", "", "", "", MdlAuto.StrAccYear);
            if (Filldt.Rows.Count > 0)
            {
                FGrdManufacturing.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FGrdManufacturing);
            }
            else
            {
                FGrdManufacturing.DataSource = Filldt;
                FGrdManufacturing.Refresh();
            }

               /* for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FGrdManufacturing.Rows.Add();

                    FGrdManufacturing[i + 1, 1] = Filldt.Rows[i]["LocationCode"].ToString();
                    FGrdManufacturing[i + 1, 2] = Filldt.Rows[i]["EntryNo"].ToString();
                    FGrdManufacturing[i + 1, 3] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdManufacturing[i + 1, 4] = Filldt.Rows[i]["PartNo"].ToString();
                    FGrdManufacturing[i + 1, 6] = Filldt.Rows[i]["CustCode"].ToString();
                    FGrdManufacturing[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustCode"].ToString());
                    //FGrdAnalysis[i + 1, 6] = SW.SWGet_Name("Customer", "Tbl_Tbl_NPDAPQPHd", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    //FlexGrdEAPQP[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    //FlexGrdEAPQP[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());

                }
                SW.SWRowHeaderNoComp(FGrdManufacturing);*/
            
        }

        private void FillGrid1()
        {
            DataTable Filldt = new DataTable();
            //FGrdManufacturing.Rows.Count = 1;

            Filldt = BL.selectNPDFR("ShowAll", "", "", "", MdlAuto.StrAccYear);
            if (Filldt.Rows.Count > 0)
            {
                FGrdManufacturing.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FGrdManufacturing);

            }
            else
            {
                FGrdManufacturing.DataSource = Filldt;
                FGrdManufacturing.Refresh();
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
                if (MdlAuto.EnqDasdBDFeasibility == 1)
                {
                    if (CmbSaveOption.Text == "")
                    {
                        MessageBox.Show("Please Select Save Option", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                        CmbSaveOption.Focus();
                        return;
                    }
                    

                }
                //else
                //{
                //    if (CmbSaveOption.Text == "")
                //    {
                //        MessageBox.Show("Please Select Save Option", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                //        CmbSaveOption.Focus();
                //        return;
                //    }
                    
                //}
               
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtLocationCode.Focus();
                    return;
                }
                if (CboEType.Text == "")
                {
                    MessageBox.Show("Enquiry Type Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    CboEType.Focus();
                    return;
                }
                if (TxtAEnquiryNo.Text == "")
                {
                    MessageBox.Show("EnquiryNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtAEnquiryNo.Focus();
                    return;
                }
                if (TxtOrder.Text == "")
                {
                    MessageBox.Show("Order Qty Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOrder.Focus();
                    return;
                }
               

                if (TxtPartNo.Text == "")
                {
                    MessageBox.Show("PartNo Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPartNo.Focus();
                    return;
                }
                if (TxtCustomerCode.Text == "")
                {
                    MessageBox.Show("CustomerCode Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtMonthSch.Focus();
                    return;
                }
                if (TxtOverAll.Text == "")
                {
                    MessageBox.Show("OverAll Conclusion Should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtOverAll.Focus();
                    return;
                }
                if (Feasibility == 0)
                {
                    MessageBox.Show("Acceptance Not Done", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
              
                else
                {
                    //if (SW.ValidateForm(this))
                    //{
                    if (SW.SWFlxGridValidate(GrdItemsReq))
                    {
                        if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            ChangeRecord(StrAction);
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

        private void BtnShow_Click(object sender, EventArgs e)
        {
            try
            {
                TxtEEntryNo.Clear();
                FillGrid1();
                TxtEEntryNo.Focus();
                TxtEPartNo.Clear();
                TxtEPartNo.Focus();
                TxtEPartName.Clear();
                TxtEPartName.Focus();
                TxtECustomerCode.Clear();
                TxtECustomerCode.Focus();
                TxtECustomerName.Clear();
                TxtECustomerName.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdManufacturing);
        }

        public void DisplayHeaderTable(String FlagType, String EntryNo)
        {
            DataTable DS = new DataTable();
            DS = BL.selectNPDFR("SelectHd", EntryNo, "", "", "");
            if (DS.Rows.Count > 0)
            {
                TxtAccYear.Text = DS.Rows[0]["Accyear"].ToString();
                if (Convert.ToString(DS.Rows[0]["EntryDate"]) == "")
                {
                    TxtEntryDate.Text = "";
                }
                else
                {
                    TxtEntryDate.Text = (Convert.ToDateTime(DS.Rows[0]["EntryDate"]).ToString("dd/MM/yyyy"));
                }
                TxtCustomerCode.Text = DS.Rows[0]["CustCode"].ToString();
                TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[0]["CustCode"].ToString());
                TxtPartNo.Text = DS.Rows[0]["PartNo"].ToString();
                TxtPartName.Text = DS.Rows[0]["ProductDescription"].ToString();
                TxtLocationCode.Text = DS.Rows[0]["LocationCode"].ToString();
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", DS.Rows[0]["LocationCode"].ToString());

                TxtOrder.Text = DS.Rows[0]["OrderQty"].ToString();
                TxtEnqNo.Text = DS.Rows[0]["EnquiryNo"].ToString();
                if (Convert.ToString(DS.Rows[0]["EnquiryDate"]) == "")
                {
                    TxtEnqDt.Text = "";
                }
                else
                {
                    TxtEnqDt.Text = (Convert.ToDateTime(DS.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                }

                TxtProduct.Text = DS.Rows[0]["ProductDescription"].ToString();
                TxtMonthSch.Text = DS.Rows[0]["MonthlySchedule"].ToString();
                TxtOverAll.Text = DS.Rows[0]["OverAllConclusion"].ToString();
                if (Convert.ToString(DS.Rows[0]["ManuFeasibility"]).ToString() == "Yes")
                {
                    CheckFeasibilty.Checked = true;
                }
                else
                {
                    CheckFeasibilty.Checked = false;
                }
               // CmbManfacturing.Text = DS.Rows[0]["ManuFeasibility"].ToString();
                CboEType.Text = DS.Rows[0]["EnquiryType"].ToString();
                TxtAEnquiryNo.Text = DS.Rows[0]["CustEnquiryNo"].ToString();
                TxtPreparedBy.Text = DS.Rows[0]["PreparedBy"].ToString();
                TxtApprovedBy.Text = DS.Rows[0]["ApprovedBy"].ToString();
                TxtClarificationRemarks.Text = DS.Rows[0]["ClarificationRemarks"].ToString();
            }
        }

        public void DisplayDtTable(String FlagType, String EntryNo)
        {
            GrdItemsReq.Rows.Count = 1;
            DataTable DS = new DataTable();
            DS = BL.selectNPDFR("SelectDt", EntryNo, "", "", "");

            DataTable dt1 = BL.selectNPDFR("SelectFeaDescription", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
            int row1 = dt1.Rows.Count;
            GrdItemsReq.Rows.Count = 1;
            if (row1 > 0)
            {
                for (int i = 0; i < row1; i++)
                {
                    GrdItemsReq.Rows.Add();
                    if (Convert.ToInt32(dt1.Rows[i]["Criteria"]) == 1)
                    {
                        CellStyle cs = GrdItemsReq.Styles.Add("First");
                        cs.BackColor = Color.GreenYellow;
                        GrdItemsReq.Rows[i + 1].Style = cs;
                        //ColorCount += 1;
                        //GrdItemsReq[GrdItemsReq.Rows.Count - 1, 1] = dt1.Rows[i]["Description"].ToString();
                        //GrdItemsReq[GrdItemsReq.Rows.Count - 1, 3] = Convert.ToString(dt1.Rows[i]["DescAccept"]);
                    }
                    //else
                    //{

                    //    GrdItemsReq[GrdItemsReq.Rows.Count - 1, 1] = dt1.Rows[i]["Description"].ToString();

                    //    GrdItemsReq[GrdItemsReq.Rows.Count - 1, 3] = Convert.ToString(dt1.Rows[i]["DescAccept"]);
                    //}
                }
            }
            int row = DS.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i < row; i++)
                {
                    //GrdItemsReq.Rows.Add();
                    GrdItemsReq[i + 1, 1] = DS.Rows[i]["Description"].ToString();
                    GrdItemsReq[i + 1, 2] = DS.Rows[i]["Requirement"].ToString();
                    GrdItemsReq[i + 1, 3] = DS.Rows[i]["Availability"].ToString();
                    GrdItemsReq[i + 1, 4] = DS.Rows[i]["Remarks"].ToString();
                }
            }
            if (CheckFeasibilty.Checked == true)
            {

                LabFeasibility.Visible = true;
                LabFeasibility.Text = "Feasible";
                LabFeasibility.ForeColor = Color.Green;
            }
            SW.SWRowHeaderNocomp(GrdItemsReq);
        }



        public void DisplayDtTable7(String FlagType, String EntryNo)
        {

            DataTable dt = new DataTable();

            dt = BL.selectNPDFR("SelectExcel", EntryNo,"", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                DtData7 = dt.Copy();
            }
            //    for (int i = 0; i <= dt.Rows.Count - 1; i++)
            //    {
            //        GrdFeasibilityRev.Rows.Add();
            //        TxtInnEnq1.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
            //        TxtInnerCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
            //        TxtInnerCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
            //        TxtInnerPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
            //        TxtInnerPartName.Text = dt.Rows[i]["InnPartName"].ToString();
            //        GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
            //        GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
            //        //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
            //        //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
            //        GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

            //    }
               
            //}
            ////else
            ////{
            ////    BtnPreview.Enabled = false;
            ////}
            //SW.SWRowHeaderNo(GrdFeasibilityRev);


        }


        public void DisplayDtTable8(String FlagType, String EntryNo)
        {

            //DataTable dt = new DataTable();
            //GrdCustEnq.RowCount = 1;
            //dt = BL.selectNPDFR("UpdateAll", TxtAEnquiryNo.Text, TxtCustomerCode.Text, "", "");
            //int row = dt.Rows.Count;
            //if (row > 0)
            //{
            //    for (int i = 0; i <= dt.Rows.Count - 1; i++)
            //    {
            //        GrdCustEnq.Rows.Add();
            //        TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
            //        TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
            //        TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
            //        TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
            //        TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
            //        GrdCustEnq.Rows.Clear();

            //    }
            //}
            //SW.SWRowHeaderNo(GrdCustEnq);


        }
        private void FrmFR_Activated(object sender, EventArgs e)
        {

            try
            {
                String Temp = "";
                //    Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "0";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
                // Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsTIS", "Parent", "Process Input", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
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


        public void Callsearch(string _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "Location":

                        SW.SWComSearch("select distinct LocationCode,Locationname from Tbl_Location", "Location", "LocationCode", "LocationName", this, "", "Location Code", "Location Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Part":

                    //    SW.SWComSearch("select distinct a.PartNo,a.PartName,Quantity from Tbl_EnquiryDt a where a.EnquiryNo='" + TxtAEnquiryNo.Text + "' and a.PartNo not in (Select b.PartNo from Tbl_Feasibility b  where a.PartNo=b.PartNo and a.EnquiryNo=b.CustEnquiryNo)", "Part", "PartNo", "PartName", this, "where", "Part No", "Part Name", "Asc", "Quantity", "Quantity", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;


                    //case "Part":
                    //    SW.SWComSearch("select distinct b.ItemCode,a.ItemName,b.CustomerCode,c.CustomerName from Tbl_ItemHd a, Tbl_NpdPartMaster b, Tbl_CustomerHt c where a.ItemCode=b.ItemCode and b.CustomerCode=c.CustomerCode and b.ItemCode not in (Select distinct d.PartNo from  Tbl_NPDProcessInputHd d where b.ItemCode=d.PartNo)", "Part", "ItemCode", "ItemName", this, "", "Item Code", "Item Name", "Asc", "CustomerCode", "Customer Code", "CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                    //    break;
                    case "Part":
                         String StrSql = "select a.PartNo,a.ItemName,a.CustomerCode,a.CustomerName,a.Quantity from ViwFeasibilityItem a,tbl_enquiryDt b where a.EnquiryNo=b.EnquiryNo and a.PartNo=b.PartNo  and a.EnquiryNo='" + TxtAEnquiryNo.Text + "'";
                         SW.SWComSearch(StrSql, "Part", "b.SINo", "a.ItemName", this, "", "Item Code", "Item Name", "Asc", "a.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "a.Quantity", "Quantity", "", "", "", "", "", 0, "");
                       //SW.SWComSearch("select distinct b.PartNo,b.PartName,c.CustomerCode,c.CustomerName from Tbl_EnquiryDt b, Tbl_EnquiryHd c where b.EnquiryNo=c.EnquiryNo and b.EnquiryNo='" + TxtAEnquiryNo.Text + "' and b.PartNo not in (Select distinct d.PartNo from  Tbl_NPDProcessInputHd d where b.PartNo=d.PartNo)", "Part", "b.PartNo", "b.PartName", this, "", "Part No", "Part Name", "Asc", "c.CustomerCode", "Customer Code", "c.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                        break;
                    //case "Entry":
                    //    SW.SWComSearch("select distinct EntryNo from Tbl_Feasibility ", "Entry", "EntryNo", "", this, "", "Entry No", "", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "Customer":
                        SW.SWComSearch("select distinct CustomerCode,CustomerName from Tbl_Customer ", "Customer", "CustomerCode", "CustomerName", this, "", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Enquiry":
                        if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT1")
                        {
                            SW.SWComSearch("select distinct a.EnquiryNo,a.EnquiryDate,a.CustomerName from ViwFeasibilityItem a INNER join tbl_enquiryhd b on a.EnquiryNo=b.EnquiryNo where 1=1", "Enquiry", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Asc", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                            EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                            EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", EmployeeCode);

                            SW.SWComSearch("select distinct a.EnquiryNo,a.EnquiryDate,a.CustomerName from ViwFeasibilityItem a INNER join tbl_enquiryhd b on a.EnquiryNo=b.EnquiryNo where b.ContactPerson='" + EmployeeName + "'", "Enquiry", "a.EnquiryNo", "a.EnquiryDate", this, "where", "Enquiry No", "Enquiry Date", "Asc", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", "", "", 0, "");
                        }

                       
                        break;

                    case "FR":
                        //int CurrentRow = GrdItemSourcing.Row;
                        //string Description = Convert.ToString(GrdItemSourcing[CurrentRow, 1]);
                        SW.SWComSearch("select distinct Description,Requirement from Tbl_TmpItemReqDt where Availability = 'BoughtOut' ", "FR", "Description", "Requirement", this, "where", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        //and Description not in ('" + Description + "')
                        break;

                    case "Equipment":
                        SW.SWComSearch("select distinct Description,Requirement from Tbl_TmpItemReqDt", "Equipment", "Description", "Requirement", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Machinery":
                        SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt where EquipmentReq='OutSource'", "Machinery", "ProcessesIdentified", "EquipmentReq", this, "where", "Processes Identified", "Equipment Req", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Mould":
                        SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt", "Mould", "ProcessesIdentified", "EquipmentReq", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ProductionCapacity":
                        SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt", "ProductionCapacity", "ProcessesIdentified", "EquipmentReq", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "ApprovedBy":
                        SW.SWComSearch("select distinct EmployeeCode,EmployeeName from Tbl_EmployeeMaster ", "ApprovedBy", "EmployeeCode", "EmployeeName", this, "", "Employee Code", "Employee Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "TestReq":
                        SW.SWComSearch("select distinct ProcessesIdentified,EquipmentReq from Tbl_TmpEquipReqDt", "TestReq", "ProcessesIdentified", "EquipmentReq", this, "", "Description", "Requirement", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "Description":
                        SW.SWComSearch("select Distinct EntryNo,Description from  Tbl_FeasibilityReg ", "Description", "EntryNo", "Description", this, "", "Entry No", "Description", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    //case "EditCustomer":
                    //    SW.SWComSearch("select distinct a.CustCode,b.CustomerName from Tbl_Feasibility a,Tbl_CustomerHt b where a.CustCode=b.CustomerCode", "EditCustomer", "a.CustCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Asc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                    //    break;

                    case "EditCustomer":
                        string str1 = " select distinct a.CustCode,b.CustomerName from Tbl_Feasibility a,Tbl_CustomerHt b where a.CustCode=b.CustomerCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtEPartNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str1 = str1 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        SW.SWComSearch(str1, "EditCustomer", "a.CustCode", "b.CustomerName", this, "where", "Customer Code", "Customer Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditPartNo":
                        string str2 = "select distinct a.PartNo,b.ItemName from Tbl_Feasibility a,Tbl_ItemHd b where a.PartNo=b.ItemCode and AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtECustomerCode.Text != "")
                        {
                            str2 = str2 + " and" + " " + "a.CustCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str2 = str2 + " and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str2 = str2 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        SW.SWComSearch(str2, "EditPartNo", "a.PartNo", "b.ItemName", this, "where", "Part No", "Part Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditEntryNo":
                        string str3 = "select distinct a.EntryNo,a.EntryDate from Tbl_Feasibility a where AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtECustomerCode.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.CustCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        if (TxtEPartNo.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtELocation.Text != "")
                        {
                            str3 = str3 + "and" + " " + "a.LocationCode=" + "'" + TxtELocation.Text + "'";
                        }
                        SW.SWComSearch(str3, "EditEntryNo", "a.EntryNo", "a.EntryDate", this, "where", "Entry No", "Entry Date", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EditLocation":
                        string str4 = " select distinct  a.LocationCode,b.LocationName FROM Tbl_Feasibility a,Tbl_Location b where a.LocationCode=b.LocationCode and a.AccYear='" + SWOT_MFG.MdlAuto.StrAccYear + "'";

                        if (TxtEPartNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.PartNo=" + "'" + TxtEPartNo.Text + "'";
                        }
                        if (TxtEEntryNo.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.EntryNo=" + "'" + TxtEEntryNo.Text + "'";
                        }
                        if (TxtECustomerCode.Text != "")
                        {
                            str4 = str4 + "and" + " " + "a.CustCode=" + "'" + TxtECustomerCode.Text + "'";
                        }
                        SW.SWComSearch(str4, "EditLocation", "a.LocationCode", "b.LocationName", this, "where", "Location Code", "Location Name", "Desc", "", "", "", "", "", "", "", "", "", "", "", 0, "");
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
                    case "Location":
                        TxtLocationCode.Text = FrmView.listvar;
                        TxtLocationName.Text = FrmView.ListSubVar;
                        break;

                    case "EditLocation":
                        TxtELocation.Text = FrmView.listvar;
                        TxtELocationName.Text = FrmView.ListSubVar;
                        break;
                    case "Entry":
                        TxtEEntryNo.Text = FrmView.listvar;
                        DataTable dtNew = BL.selectNPDFR("ViewAllNew", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
                        int rowNew = dtNew.Rows.Count;
                        if (rowNew > 0)
                        {
                            DtData7 = dtNew.Copy();
                        }
                        break;
                    case "Part":
                        TxtPartNo.Text = FrmView.listvar;
                        TxtPartName.Text = FrmView.ListSubVar;
                        TxtOrder.Text = FrmView.ListSubVar3;
                        DtData7.Rows.Clear();
                        DataTable dt = BL.selectNPDFR("ViewAll", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
                        int row = dt.Rows.Count;
                        if (row > 0)
                        {
                            DtData7 = dt.Copy();
                        }
                        DataTable dt1 = BL.selectNPDFR("SelectFeaDescription", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
                        int row1 = dt1.Rows.Count;
                        GrdItemsReq.Rows.Count = 1;   
                        if (row1 > 0)
                        {
                            for (int i = 0; i < row1; i++)
                            {
                                GrdItemsReq.Rows.Add();
                                if (Convert.ToInt32(dt1.Rows[i]["Criteria"]) == 1)
                                {
                                CellStyle cs = GrdItemsReq.Styles.Add("First");
                                cs.BackColor = Color.GreenYellow;
                                GrdItemsReq.Rows[i + 1].Style = cs; 
                                ColorCount += 1;
                                GrdItemsReq[GrdItemsReq.Rows.Count - 1, 1] = dt1.Rows[i]["Description"].ToString();
                                GrdItemsReq[GrdItemsReq.Rows.Count - 1, 3] = Convert.ToString(dt1.Rows[i]["DescAccept"]);
                                }
                                else
                                {

                                GrdItemsReq[GrdItemsReq.Rows.Count - 1, 1] = dt1.Rows[i]["Description"].ToString();
                               
                                GrdItemsReq[GrdItemsReq.Rows.Count - 1, 3] = Convert.ToString(dt1.Rows[i]["DescAccept"]);
                                }
                            }
                        }
                        SW.SWRowHeaderNocomp(GrdItemsReq);
                        LabFeasibility.Visible = true;
                        LabFeasibility.Text = "Not Feasible";
                        LabFeasibility.ForeColor = Color.Red;

                        break;
                    case "Customer":
                        TxtCustomerCode.Text = FrmView.listvar;
                        TxtCustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "ApprovedBy":
                        TxtApprovedBy.Text = FrmView.ListSubVar;
                        //TxtCustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "Enquiry":
                        //  DataTable dtMIM = new DataTable();
                        //if (SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT" || SWOT_MFG.MdlAuto.StrUserName.ToUpper() == "SWOT1")
                        //{
                          
                        //}
                        //else
                        //{
                        //    EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);

                        //    EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_employeemaster", "EmployeeCode", EmployeeCode);

                        //    dtMIM = BL.selectNPDFR("SelectMIn",  TxtLocationCode.Text, SWOT_MFG.MdlAuto.StrAccYear, EmployeeName, "");
                        //    if (dtMIM.Rows.Count > 0)
                        //    {
                        //        int INCNO = Convert.ToInt16(SW.SWGet_Name("IncNo", "Tbl_EnquiryHd", "EnquiryNo", FrmView.listvar));
                        //        int minincno = Convert.ToInt16(dtMIM.Rows[0]["IncNo"].ToString());
                        //        if (minincno < INCNO)
                        //        {
                        //            MessageBox.Show("Previous EnquiryNo Not Feasible");
                        //            return;
                        //        }

                        //    }
                        //}
                        TxtAEnquiryNo.Text = FrmView.listvar;
                        //DateTime Date = Convert.ToDateTime("EnquiryDate");
                        TxtCustomerCode.Text = SW.SWGet_Name("CustomerCode", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtEnqNo.Text = SW.SWGet_Name("CustEnquiryNo", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtEnqDt.Text = Convert.ToDateTime(SW.SWGet_Name("EnquiryDate", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text)).ToString("dd/MM/yyyy");
                        CboEType.Text = SW.SWGet_Name("EType", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        //TxtPartNo.Text = SW.SWGet_Name("PartNo", "Tbl_EnquiryDt", "EnquiryNo", TxtAEnquiryNo.Text);
                        //TxtOrder.Text = SW.SWGet_Name("Quantity", "Tbl_EnquiryDt", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);
                        TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_EnquiryHD", "EnquiryNo", TxtAEnquiryNo.Text);

                        DataTable dtnew = BL.selectNPDFR("SelectPartCount", TxtAEnquiryNo.Text, "", "", "");
                           int row2 = dtnew.Rows.Count;
                        if (row2 > 0)
                        {
                            if (Convert.ToInt32(dtnew.Rows[0]["Count"]) == 1)
                            {
                                TxtPartNo.Text = SW.SWGet_Name("PartNo", "Tbl_EnquiryDt", "EnquiryNo", TxtAEnquiryNo.Text);
                                TxtPartName.Text = SW.SWGet_Name("PartName", "Tbl_EnquiryDt", "EnquiryNo", TxtAEnquiryNo.Text);
                                TxtOrder.Text = SW.SWGet_Name("Quantity", "Tbl_EnquiryDt", "PartNo", TxtPartNo.Text);


                                DataTable dt232 = BL.selectNPDFR("ViewAll", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
                                int row213 = dt232.Rows.Count;
                                if (row213 > 0)
                                {
                                    DtData7 = dt232.Copy();
                                }
                                DataTable dtdes = BL.selectNPDFR("SelectFeaDescription", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
                                int rowdes = dtdes.Rows.Count;
                                GrdItemsReq.Rows.Count = 1;
                                if (rowdes > 0)
                                {
                                    for (int i = 0; i < rowdes; i++)
                                    {
                                        GrdItemsReq.Rows.Add();
                                        if (Convert.ToInt32(dtdes.Rows[i]["Criteria"]) == 1)
                                        {
                                            CellStyle cs = GrdItemsReq.Styles.Add("First");
                                            cs.BackColor = Color.GreenYellow;
                                            GrdItemsReq.Rows[i + 1].Style = cs;
                                            ColorCount += 1;
                                            GrdItemsReq[GrdItemsReq.Rows.Count - 1, 1] = dtdes.Rows[i]["Description"].ToString();
                                            GrdItemsReq[GrdItemsReq.Rows.Count - 1, 3] = Convert.ToString(dtdes.Rows[i]["DescAccept"]);
                                        }
                                        else
                                        {

                                            GrdItemsReq[GrdItemsReq.Rows.Count - 1, 1] = dtdes.Rows[i]["Description"].ToString();

                                            GrdItemsReq[GrdItemsReq.Rows.Count - 1, 3] = Convert.ToString(dtdes.Rows[i]["DescAccept"]);
                                        }


                                    }
                                }
                                SW.SWRowHeaderNocomp(GrdItemsReq);


                            }
                            LabFeasibility.Visible = true;
                            LabFeasibility.Text = "Not Feasible";
                            LabFeasibility.ForeColor = Color.Red;
                        }
                  
                        //else
                        //{
                        //    BtnPreview.Enabled = false;
                        //}
                        break;

                  

                    case "EditCustomer":
                        TxtECustomerCode.Text = FrmView.listvar;
                        TxtECustomerName.Text = FrmView.ListSubVar;
                        break;

                    case "EditPartNo":
                        TxtEPartNo.Text = FrmView.listvar;
                        TxtEPartName.Text = FrmView.ListSubVar;
                        break;


                    case "EditEntryNo":
                        TxtEEntryNo.Text = FrmView.listvar;
                        //TxtECustomerName.Text = FrmView.ListSubVar;
                        break;
                    case "Description":

                        int RowCount1 = GrdItemsReq.Rows.Count;
                          if ((GrdItemsReq.Row + 1) == RowCount1)
                        {

                            RowCount1 = GrdItemsReq.Rows.Count;
                            GrdItemsReq[RowCount1 - 1, 1] = FrmView.ListSubVar;
                            GrdItemsReq[RowCount1 - 1, 2] ="No";
                        }
                        else
                        {
                            int selectRow1 = GrdItemsReq.Row;
                         
                                GrdItemsReq[selectRow1, 1] = FrmViewNew.listvar;
                                GrdItemsReq[selectRow1, 2] ="No";
                        }
                          SW.SWRowHeaderNocomp(GrdItemsReq);
                        //int CurRow = GrdItemsReq.RowSel;
                        //GrdItemsReq[CurRow, 1] = FrmView.ListSubVar;
                        //GrdItemsReq[CurRow, 2] ="No";
                        //SW.SWRowHeaderNocomp(GrdItemsReq);
                        break; 


                }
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.Show(this);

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
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            //try
            //{
            //    if (BtnSubmit.Text == "&Submit")
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReview");
            //        FrmV.Show(this);

            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            //    {
            //        Callsearch("Customer");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReview");
            //        FrmV.ShowDialog(this);
            //        e.Handled = true;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            //int keyCode = (int)Keys.F1;
            //if ((int)e.KeyCode == keyCode)
            //{
            //    Callsearch("Customer");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReview");
            //    FrmV.ShowDialog(this);
            //}
            //else
            //{
            //    e.SuppressKeyPress = false;
            //}
        }

        private void TxtEEntryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("EditEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditEntryNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditEntryNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                SW.SetFunctionalrights("Marketing", "Feasibility Review");
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    //SW.SetFunctionalrights("NPD", "APQP");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    //GrdEquipReq.Rows.Count = 1;
                    //GrdEquipReq.Rows.Count = 2;
                    //GrdProdCapacity.Rows.Count = 2;
                    //GrdProdCapacity.Rows.Count = 3;
                    GrdItemsReq.Rows.Count = 1;
                    GrdItemsReq.Rows.Count = 2;
                    //GrdItemSourcing.Rows.Count = 1;
                    //GrdItemSourcing.Rows.Count = 2;
                    //GrdOutSourcing.Rows.Count = 1;
                    //GrdOutSourcing.Rows.Count = 2;
                    //GrdDiesReq.Rows.Count = 1;
                    //GrdDiesReq.Rows.Count = 2;
                    //GrdInstReq.Rows.Count = 1;
                    //GrdInstReq.Rows.Count = 2;
                    SW.SWCntrlsClear(this);
                    StrAction = "Save";
                    BtnSubmit.Text = "&Submit";
                    LblAttachment.Visible = false;
                    LabFeasibility.Visible = false;
                    ColorCount = -1;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    SW.SWRowHeaderNoComp(GrdItemsReq);
                    //SW.SWRowHeaderNoComp(GrdItemSourcing);
                    //SW.SWRowHeaderNoComp(GrdOutSourcing);
                    //SW.SWRowHeaderNoComp(GrdDiesReq);
                    //SW.SWRowHeaderNoComp(GrdInstReq);
                    //SW.SWRowHeaderNocomp1(GrdEquipReq);
                    //SW.SWRowHeaderNocomp1(GrdProdCapacity);
                    TxtPreparedBy.Text = MdlAuto.StrUserName;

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

        private void BtnGet_Click(object sender, EventArgs e)
        {
            //FGrdManufacturing.Rows.Count = 1;

            DataTable DS = new DataTable();
            DS = BL.selectNPDFR("Get", TxtEEntryNo.Text, TxtEPartNo.Text, TxtECustomerCode.Text, MdlAuto.StrAccYear);
            int row = DS.Rows.Count;
            if (row > 0)
            {
                FGrdManufacturing.DataSource = DS;
                SW.SWRowHeaderNocomp(FGrdManufacturing);
            }
            else
            {
                FGrdManufacturing.DataSource = DS;
                FGrdManufacturing.Refresh();
            }
                /*for (int i = 0; i < row; i++)
                {
                    FGrdManufacturing.Rows.Add();
                    // FlexAppotEdit[i + 1, 0] = DS.Rows[i]["RowNumber"].ToString();
                    FGrdManufacturing[i + 1, 1] = DS.Rows[i]["LocationCode"].ToString();
                    FGrdManufacturing[i + 1, 2] = DS.Rows[i]["EntryNo"].ToString();
                    FGrdManufacturing[i + 1, 3] = Convert.ToDateTime(DS.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FGrdManufacturing[i + 1, 4] = DS.Rows[i]["PartNo"].ToString();

                    FGrdManufacturing[i + 1, 6] = DS.Rows[i]["CustCode"].ToString();
                    FGrdManufacturing[i + 1, 7] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", DS.Rows[i]["CustCode"].ToString());
                }
                SW.SWRowHeaderNocomp(FGrdManufacturing);*/
            
        }

        private void button1_Click(object sender, EventArgs e)
        {
            TxtEEntryNo.Clear();
            TxtEPartNo.Clear();
            TxtEPartName.Clear();
            TxtECustomerCode.Clear();
            TxtECustomerName.Clear();
            TxtELocation.Clear();
            TxtELocationName.Clear();
        }

        private void FGrdManufacturing_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                int selectedRow = FGrdManufacturing.Row;
                if (FGrdManufacturing.MouseRow > 0)
                {
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FGrdManufacturing[selectedRow, 1]) != "")
                        {
                            if (FGrdManufacturing.ColSel == 8)
                            {
                                SW.SetFunctionalrights("Marketing", "Feasibility Review");
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
                                string sp = (Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                TxtEntryNo.Text = Convert.ToString(FGrdManufacturing[selectedRow, 2]).Substring(sps[0].Length - 5, 5);
                                DisplayHeaderTable("SelectHd", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable("SelectDt", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //DisplayDtTable1("Selectsourcing", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //DisplayDtTable2("SelectOutSourcing", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //DisplayDtTable3("SelectDiesReq", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //DisplayDtTable4("SelectInstrument", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //DisplayDtTable5("SelectProductionCapacity", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //DisplayDtTable6("SelectEquipReq", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable7("SelectExcel", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                DisplayDtTable8("UpdateAll", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                TbCtrlAPQP.SelectedTab = Add;

                                SW.SWFormButtonStatus(this, "Update");
                            }
                            else if (FGrdManufacturing.ColSel == 9)
                            {
                                SW.SetFunctionalrights("Marketing", "Feasibility Review");

                                string Entry = Convert.ToString(FGrdManufacturing[selectedRow, 1]);
                                string TblPlanNo = SW.SWGet_Name("EntryNo", "Tbl_Feasibility", "EntryNo", Entry);
                                string Enquiry = SW.SWGet_Name("CustEnquiryNo", "Tbl_Feasibility", "EntryNo", Convert.ToString(FGrdManufacturing[selectedRow, 2]));
                                //if (Entry == TblPlanNo)
                                //{
                                if (SW.ChkReverseData("This Feasibility No", "Tbl_QuotationHd", "EnquiryNo", Enquiry, "", "", "Customer Quotation"))
                                {
                                    if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                    {
                                        String StrDeleteErrorResult;
                                        DataTable DeleteDtData = new DataTable();
                                        DeleteDtData = BL.DeleteNPDFR(Convert.ToString(FGrdManufacturing[selectedRow, 2]), "Delete", "", "", "");
                                        StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);

                                        MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                        //DtData.Rows.Clear();
                                        //FGrdManufacturing.Rows.Count = 1;
                                        //FGrdManufacturing.Rows.Count = 2;
                                        SW.SWCntrlsClear(this);
                                        StrAction = "Save";
                                        SW.SWFormButtonStatus(this, "Save");
                                        FillGrid();

                                    }
                                }
                            }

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

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            //TxtEnqDt.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
        }

        private void GrdItemsReq_RowsAdded(object sender, DataGridViewRowsAddedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdItemsReq);
        }

        private void GrdItemsReq_RowsRemoved(object sender, DataGridViewRowsRemovedEventArgs e)
        {
            SW.SWRowHeaderNoComp(GrdItemsReq);
        }

        private void GrdFill()
        {
            //GrdProdCapacity.Clear();
            //GrdProdCapacity.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            //GrdProdCapacity.Rows[1].AllowMerging = true;
            //GrdProdCapacity.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Rows[2].AllowMerging = true;
            //GrdProdCapacity.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //GrdProdCapacity.Cols[0].AllowMerging = true;
            //GrdProdCapacity.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[1].AllowMerging = true;
            //GrdProdCapacity.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[2].AllowMerging = true;
            //GrdProdCapacity.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Rows[0].AllowMerging = true;
            //GrdProdCapacity.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            ////GrdProdCapacity.Cols[3].AllowMerging = true;

            //GrdProdCapacity.Cols[3].AllowMerging = true;
            //GrdProdCapacity.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[4].AllowMerging = true;
            //GrdProdCapacity.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[5].AllowMerging = true;
            //GrdProdCapacity.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[6].AllowMerging = true;
            //GrdProdCapacity.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[7].AllowMerging = true;
            //GrdProdCapacity.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //GrdProdCapacity.Cols[8].AllowMerging = true;
            //GrdProdCapacity.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



            //GrdProdCapacity[0, 0] = "SINo";
            //GrdProdCapacity[1, 0] = "SINo";
            //GrdProdCapacity[0, 1] = "Process Description";
            //GrdProdCapacity[1, 1] = "Process Description";

            //GrdProdCapacity[0, 2] = "Hours in Nos";
            //GrdProdCapacity[1, 2] = "Hours in Nos";



            //GrdProdCapacity[0, 3] = "Capacity Per Machine1";
            //GrdProdCapacity[0, 4] = "Capacity Per Machine2";
            //GrdProdCapacity[0, 5] = "Capacity Per Machine3";




            //GrdProdCapacity[1, 3] = "For One Shifts";

            //GrdProdCapacity[1, 4] = "For Two Shifts";

            //GrdProdCapacity[1, 5] = "For Three Shifts";


            //GrdProdCapacity[0, 6] = "Machines Available";
            //GrdProdCapacity[1, 6] = "Machines Available";

            //GrdProdCapacity[0, 7] = "No Of Quantity";
            //GrdProdCapacity[1, 7] = "No Of Quantity";

            //SW.SWRowHeaderNocomp1(GrdProdCapacity);
        }



        ////private void GrdFill1()
        ////{
        ////    GrdEquipReq.Clear();
        ////    GrdEquipReq.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
        ////    GrdEquipReq.Rows[1].AllowMerging = true;
        ////    GrdEquipReq.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Rows[2].AllowMerging = true;
        ////    GrdEquipReq.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

        ////    GrdEquipReq.Cols[0].AllowMerging = true;
        ////    GrdEquipReq.Cols[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[1].AllowMerging = true;
        ////    GrdEquipReq.Cols[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[2].AllowMerging = true;
        ////    GrdEquipReq.Cols[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Rows[0].AllowMerging = true;
        ////    GrdEquipReq.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    //GrdProdCapacity.Cols[3].AllowMerging = true;

        ////    GrdEquipReq.Cols[3].AllowMerging = true;
        ////    GrdEquipReq.Cols[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[4].AllowMerging = true;
        ////    GrdEquipReq.Cols[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[5].AllowMerging = true;
        ////    GrdEquipReq.Cols[5].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[6].AllowMerging = true;
        ////    GrdEquipReq.Cols[6].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[7].AllowMerging = true;
        ////    GrdEquipReq.Cols[7].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
        ////    GrdEquipReq.Cols[8].AllowMerging = true;
        ////    GrdEquipReq.Cols[8].StyleNew.TextAlign = TextAlignEnum.CenterCenter;



        ////    GrdEquipReq[0, 0] = "SI.No";
        ////    GrdEquipReq[1, 0] = "SI.No";
        ////    GrdEquipReq[0, 1] = "ProcessesIdentified";
        ////    GrdEquipReq[1, 1] = "Processes Identified";

        ////    GrdEquipReq[0, 2] = "EquipmentReq";
        ////    GrdEquipReq[1, 2] = "EquipmentReq";



        ////    GrdEquipReq[0, 3] = "Available";
        ////    GrdEquipReq[1, 3] = "NotAvailable";


        ////}

        private void GrdItemsReq_KeyDown(object sender, KeyEventArgs e)
        {

            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemsReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemsReq);
                    SW.SWRowHeaderNocomp(GrdItemsReq);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdItemsReq);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemsReq, GrdItemsReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
        }

        private void GrdItemSourcing_KeyDown(object sender, KeyEventArgs e)
       {
        //    if (e.KeyCode == Keys.F2)
        //    {
        //        if (GrdItemSourcing.Rows.Count > 1)
        //        {
        //            SW.C1RowDelete(GrdItemSourcing);
        //            SW.SWRowHeaderNocomp(GrdItemSourcing);
        //        }
        //    }
        //    else if (e.KeyCode == Keys.F3)
        //    {
        //        e.SuppressKeyPress = true;
        //        SW.C1RowInsert(GrdItemSourcing);
        //        SW.SWRowHeaderNocomp(GrdItemSourcing);
        //    }
        //    if (e.KeyCode == Keys.Enter)
        //    {
        //        e.SuppressKeyPress = true;
        //        SW.SWFlexLastColRowGen(GrdItemSourcing, GrdItemSourcing.Cols.Count, 13);
        //        SW.SWRowHeaderNocomp(GrdItemSourcing);
        //    }
        }



        private void TbCtrlAPQP_SelectedIndexChanged(object sender, EventArgs e)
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
                    //GrdEquipReq.Rows.Count = 1;
                    //GrdEquipReq.Rows.Count = 2;
                    //GrdProdCapacity.Rows.Count = 2;
                    //GrdProdCapacity.Rows.Count = 3;
                    GrdItemsReq.Rows.Count = 1;
                    GrdItemsReq.Rows.Count = 2;
                    //GrdItemSourcing.Rows.Count = 1;
                    //GrdItemSourcing.Rows.Count = 2;
                    //GrdOutSourcing.Rows.Count = 1;
                    //GrdOutSourcing.Rows.Count = 2;
                    //GrdDiesReq.Rows.Count = 1;
                    //GrdDiesReq.Rows.Count = 2;
                    //GrdInstReq.Rows.Count = 1;
                    //GrdInstReq.Rows.Count = 2;
                    TxtPreparedBy.Text = MdlAuto.StrUserName;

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
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
            SW.SWRowHeaderNoComp(FGrdManufacturing);
        }

        private void TxtPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Part");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Part");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void CmbManfacturing_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbManfacturing_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void TxtEEntryNo_TextChanged(object sender, EventArgs e)
        {

        }

        private void TxtOrder_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (StrAction == "Update")
                {
                    if (e.KeyCode == Keys.Right || e.KeyCode == Keys.Left || e.KeyCode == Keys.RControlKey || e.KeyCode == Keys.LControlKey)
                    {
                        e.Handled = false;
                    }
                    else
                    {
                        e.Handled = true;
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

        private void TxtOrder_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                SW.SWNumeric(TxtOrder.Text, e);
                int ascii = Convert.ToInt16(e.KeyChar);
                if ((ascii >= 48 && ascii <= 57) || (ascii == 8) || (ascii == 32) || (ascii == 44))
                {
                    e.Handled = false;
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
                BL.ErrorReport(this.Text, sf.GetMethod().Name, ex.Message.ToString().Replace("'", "''"), MdlAuto.StrUserName);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GrdProdCapacity_Click(object sender, EventArgs e)
        {

        }

        private void GrdItemSourcing_KeyDown_1(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdItemSourcing.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}
            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdItemSourcing.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("FR");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdItemSourcing.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdItemSourcing);
            //        SW.SWRowHeaderNocomp(GrdItemSourcing);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdItemSourcing);
            //    SW.SWRowHeaderNocomp(GrdItemSourcing);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdItemSourcing, GrdItemSourcing.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp(GrdItemSourcing);
            //}
        }

        private void GrdEquipReq_KeyDown(object sender, KeyEventArgs e)
        {
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdEquipReq.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdEquipReq);
            //        SW.SWRowHeaderNocomp1(GrdEquipReq);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdEquipReq);
            //    SW.SWRowHeaderNocomp1(GrdEquipReq);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdEquipReq, GrdEquipReq.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp1(GrdEquipReq);
            //}
        }

        private void GrdOutSourcing_KeyDown(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdOutSourcing.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}

            //if (GrdOutSourcing.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("Machinery");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdOutSourcing.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdOutSourcing);
            //        SW.SWRowHeaderNocomp(GrdOutSourcing);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdOutSourcing);
            //    SW.SWRowHeaderNocomp(GrdOutSourcing);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdOutSourcing, GrdOutSourcing.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp(GrdOutSourcing);
            //}
        }

        private void GrdDiesReq_KeyDown(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdDiesReq.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}

            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdDiesReq.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("Mould");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}

            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdDiesReq.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdDiesReq);
            //        SW.SWRowHeaderNocomp(GrdDiesReq);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdDiesReq);
            //    SW.SWRowHeaderNocomp(GrdDiesReq);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdDiesReq, GrdDiesReq.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp(GrdDiesReq);
            //}
        }

        private void GrdProdCapacity_KeyDown(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdProdCapacity.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}

            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdProdCapacity.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("ProductionCapacity");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdProdCapacity.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdProdCapacity);
            //        SW.SWRowHeaderNocomp1(GrdProdCapacity);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdProdCapacity);
            //    SW.SWRowHeaderNocomp1(GrdProdCapacity);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdProdCapacity, GrdProdCapacity.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp1(GrdProdCapacity);
            //}
        }

        private void GrdInstReq_KeyDown(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdInstReq.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}
            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdInstReq.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("TestReq");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            //}
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdInstReq.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdInstReq);
            //        SW.SWRowHeaderNocomp(GrdInstReq);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdInstReq);
            //    SW.SWRowHeaderNocomp(GrdInstReq);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdInstReq, GrdInstReq.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp(GrdInstReq);
            //}
        }

        private void GrdItemsReq_KeyDown_1(object sender, KeyEventArgs e)
        {
            int SelectedRow = GrdItemsReq.Row;
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemsReq, GrdItemsReq.Cols.Count, 13);
            }
            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdItemsReq.ColSel == 1)
            //    {
            //        Callsearch("Description");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "EnquiryBOM");
            //        FrmV.Show(this);
            //    }
                
            //}
            if (e.KeyCode == Keys.F2)
            {
                if (GrdItemsReq.Rows.Count > 1)
                {
                    SW.C1RowDelete(GrdItemsReq);
                    SW.SWRowHeaderNocomp(GrdItemsReq);
                }
            }

            else if (e.KeyCode == Keys.F3)
            {
                e.SuppressKeyPress = true;
                SW.C1RowInsert(GrdItemsReq);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(GrdItemsReq, GrdItemsReq.Cols.Count, 13);
                SW.SWRowHeaderNocomp(GrdItemsReq);
            }
        }

        private void TxtAEnquiryNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtAEnquiryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Enquiry");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtAEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Enquiry");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void FillInnerGrid(DataTable DataTab, String st)
        {
            
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData7")
            {
                //FlxGrdCustItemMap.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData7.Rows[inti]["InnPartCode"].ToString() == (TxtPartNo.Text)))
                    {
                        
                        FlexDwgExcel.Rows.Count += 1;
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["DocNo"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DocUpload"]);
                       
                        intr += 1;

                    }
                }
            }
            // }
        }
        private void FillInnerGridCommAttch(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtData7")
            {
                //FlxGrdCustItemMap.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    //if ((DtData7.Rows[inti]["InnPartCode"].ToString() == (TxtPartNo.Text)))
                    //{

                        FlexDwgExcel.Rows.Count += 1;
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 1] = Convert.ToString(DataTab.Rows[inti]["DocNo"]);
                        FlexDwgExcel[FlexDwgExcel.Rows.Count - 1, 4] = Convert.ToString(DataTab.Rows[inti]["DocUpload"]);

                        intr += 1;

                    //}
                }
            }
            // }
        }
        private void BtnPreview_Click(object sender, EventArgs e)
        {

            groupBox3.Visible = true;
            groupBox3.BringToFront();
            btnok.Enabled = true;
            button2.Enabled = true;
            TxtInnEnq.ReadOnly = true;
            TxtInnCustCode.ReadOnly = true;
            TxtInnPartCode.ReadOnly = true;
            TxtInnEnqDate.ReadOnly = true;
            TxtInnCustName.ReadOnly = true;
            TxtInnPartName.ReadOnly = true;
            TxtInnerPartCode.Text = TxtPartNo.Text;
            TxtInnEnq1.Text = TxtEntryNo.Text;
            TxtInnerCustCode.Text = TxtCustomerCode.Text;
            TxtInnerPartCode.Text = TxtPartNo.Text;
            TxtInnerEnqDate.Text = TxtEntryDate.Text;
            TxtInnerCustName.Text = TxtCustomerName.Text;
            TxtInnEnqDate.Text = TxtEnqDt.Text;
   
            FlexDwgExcel.Rows.Count = 1;

           
           
            if (BtnSubmit.Text == "&Submit")
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGridCommAttch(DtData7, "DtData7");
                  
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    DisplayEnquiryDetails();
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            else
            {
                if (DtData7.Rows.Count >= 1)
                {
                    FillInnerGrid(DtData7, "DtData7");
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
                else
                {
                    DisplayEnquiryFeasibility();
                    if (FlexDwgExcel.Rows.Count == 1)
                    {
                        FlexDwgExcel.Rows.Count = 1;
                        FlexDwgExcel.Rows.Count = 2;
                    }
                }
            }
            //SW.SWRowHeaderNo(FlexDwgExcel);

            //if (BtnSubmit.Text == "&Update")
            //{
            //    if (BtnPreview.Text == "&Attached Preview")
            //    {
            //        DisplayEnquiryFeasibility();
            //    }
            //    else
            //    {
            //        DisplayEnquiryFeasibility();
            //    }
            //}
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }

        private void DisplayEnquiryDetails()
        {

            ////DataTable dt = BL.selectNPDFR("ViewAll", TxtPartNo.Text, TxtAEnquiryNo.Text, TxtCustomerCode.Text,"");
            //DataTable dt = BL.selectNPDFR("ViewAll", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
            //int row = dt.Rows.Count;
            //TxtInnEnq1.Text = TxtEntryNo.Text;
            //TxtInnerCustCode.Text = TxtCustomerCode.Text;
            //TxtInnerPartCode.Text = TxtPartNo.Text;
            //TxtInnerEnqDate.Text = TxtEntryDate.Text;
            //TxtInnerCustName.Text = TxtCustomerName.Text;
            //TxtInnerPartName.Text = TxtPartName.Text;
            //if (row > 0)
            //{
            //    for (int i = 0; i <= dt.Rows.Count - 1; i++)
            //    {
            //        GrdFeasibilityRev.Rows.Add();
                   
            //        GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DrawingNo"].ToString();
            //        //GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
            //        GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["FielPath"].ToString();

            //    }
            //    //BtnPreview.Enabled = true;
            //}
            ////else
            ////{
            ////    BtnPreview.Enabled = false;
            ////}
            //SW.SWRowHeaderNo(GrdCustEnq);
        }



        private void DisplayEnquiryFeasibility()
        {

            DataTable dt = BL.selectNPDFR("FeasibilityReview", TxtAEnquiryNo.Text, TxtPartNo.Text, "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    FlexDwgExcel.Rows.Add();
                    FlexDwgExcel[i + 1, 1] = dt.Rows[i]["DocNo"].ToString();
                    FlexDwgExcel[i + 1, 4] = dt.Rows[i]["DocUpload"].ToString();
                }
            }
            SW.SWRowHeaderNocomp(FlexDwgExcel);
        }

        private void btnok_Click(object sender, EventArgs e)
        {

            //InnerDataDel(DtData7);
            ////if (BtnUpload.Text == "&AttachedUpload")
            ////{
            ////    if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
            ////    {
            ////        DisplayEnquiryUpload();
            ////    }
            ////    else if (BtnSubmit.Text == "&Update")
            ////    {
            ////        DisplayEnquiryFeasibility();
            ////    }
            ////}
           
            ////}
            //TbCtrlAPQP.Visible = true;
            //groupBox1.Visible = true;
            //groupBox2.Visible = false;

        }


        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                //int CurrentRow = GrdItemsReq.RowSel;
                string VntGrnNo;
                VntGrnNo = TxtPartNo.Text;
                //string CategoryCode =
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string CategoryCode = Convert.ToString(GrdCustEnq.CurrentRow.Cells[2].Value);
                        string ItemCode = TxtInnPartCode.Text;

                        if ((DtData7.Rows[j - 1]["InnPartCode"].ToString() == TxtPartNo.Text))
                        {
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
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
        private void InnerDataDelcomAtt(DataTable DT1)
        {
            try
            {
                //int CurrentRow = GrdItemsReq.RowSel;
                string VntGrnNo;
                VntGrnNo = TxtPartNo.Text;
                //string CategoryCode =
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string CategoryCode = Convert.ToString(GrdCustEnq.CurrentRow.Cells[2].Value);
                        string ItemCode = TxtInnPartCode.Text;

                        //if ((DtData7.Rows[j - 1]["InnPartCode"].ToString() == TxtPartNo.Text))
                        //{
                            DtData7.Rows.Remove(DtData7.Rows[j - 1]);
                        //}
                        j -= 1;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;
            GrdCustEnq.RowCount = 1;
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {

            TbCtrlAPQP.Visible = false;
            groupBox1.Visible = false;
            groupBox2.Visible = true;
            groupBox3.Visible = false;
            btnok.Enabled = true;
            button2.Enabled = true;
            TxtInnEnq.ReadOnly = true;
            TxtInnCustCode.ReadOnly = true;
            TxtInnPartCode.ReadOnly = true;
            TxtInnEnqDate.ReadOnly = true;
            TxtInnCustName.ReadOnly = true;
            TxtInnPartName.ReadOnly = true;
            GrdCustEnq.RowCount = 1;
            GrdCustEnq.ReadOnly = false;
            GrdCustEnq.Rows.Clear();

            //if (BtnUpload.Text == "&AttachedUpload")
            //{
            //    //DataTable dt = BL.selectNPDFR("DataUpload", TxtPartNo.Text, TxtAEnquiryNo.Text, TxtCustomerCode.Text);
                //int row = dt.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i <= dt.Rows.Count - 1; i++)
                //    {
                //GrdFeasibilityRev.Rows.Add();
                //TxtInnEnq.Text = dt.Rows[i]["InnEnquiryNo"].ToString();
                //TxtInnCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                //TxtInnPartCode.Text = dt.Rows[i]["InnPartCode"].ToString();
                //TxtInnEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                //TxtInnCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                //TxtInnPartName.Text = dt.Rows[i]["InnPartName"].ToString();
                //TxtInnEnqDate.Text = dt.Rows[i]["InnEnquiryDate"].ToString();
                //GrdCustEnq.Rows.Clear();

                //GrdCustEnq.RowCount = 1;

            //    TxtInnEnq.Text = TxtAEnquiryNo.Text;
            //    TxtInnCustCode.Text = TxtCustomerCode.Text;
            //    TxtInnPartCode.Text = TxtPartNo.Text;
            //    TxtInnEnqDate.Text = TxtEnqDt.Text;
            //    TxtInnCustName.Text = TxtCustomerName.Text;
            //    TxtInnPartName.Text = TxtPartName.Text;
            //    GrdCustEnq.Rows.Clear();
            //    GrdCustEnq.RowCount = 1;

            //    //}
            //    //}
            //}
            if (BtnSubmit.Text == "&Update")
            {
               
                    DisplayEnquiryFeasibility();
                
            }

        }
        private void DisplayEnquiryUpload()
        {


            //DataRow DRow1 = null;
            //DtData1.Columns.Add(new DataColumn("InnEnquiryNo", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnEnquiryDate", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnPartCode", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("InnPartName", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("DocNo", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("DocName", typeof(String)));
            //DtData1.Columns.Add(new DataColumn("DocUpload", typeof(String)));

            //for (int i = 0; i < GrdCustEnq.RowCount - 1; i++)
            //{
            //    DRow7 = DtData7.NewRow();
            //    //int CurrentRow = GrdCustEnq.RowCount;
            //    DRow7["InnEnquiryNo"] = TxtInnEnq.Text;
            //    DRow7["InnEnquiryDate"] = TxtInnEnqDate.Text;
            //    DRow7["InnCustomerCode"] = TxtInnCustCode.Text;
            //    DRow7["InnCustomerName"] = TxtInnCustName.Text;
            //    DRow7["InnPartCode"] = TxtInnPartCode.Text;
            //    DRow7["InnPartName"] = TxtInnPartName.Text;

            //    DRow7["DocNo"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[0].Value);
            //    DRow7["DocName"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[1].Value);
            //    if (Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value) != "")
            //    {
            //        String Path = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);
            //        //string item = Convert.ToString(GrdCustEnq.Rows[i].Cells[1].Value);
            //        //FileCopy1(Path, item);
            //        ////  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
            //        DRow7["DocUpload"] = Convert.ToString(Path);
            //    }
            //    //DRow7["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

            //    DtData7.Rows.Add(DRow7);
            //    DtAllocate7 = DtData7;
            //}

            //SW.SWRowHeaderNo(GrdCustEnq);
        }

        private void GrdCustEnq_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCustEnq.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdCustEnq.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdCustEnq.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdCustEnq.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdCustEnq_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustEnq, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdCustEnq);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustEnq.Rows.Insert(GrdCustEnq.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustEnq);
                SW.CopyAndPaste(GrdCustEnq, e);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }


        }

        private void FileCopy1(string filepath, string Item)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string PartNo = TxtPartNo.Text;
                    string Part = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "ItemCode", TxtInnPartCode.Text);
                    string com = TxtAEnquiryNo.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    String EnquiryNo = TxtAEnquiryNo.Text.Substring(sps[0].Length - 8, 5);


                    string fileName = Loc + TxtAEnquiryNo.Text.Substring(sps[0].Length - 8, 5) + Convert.ToString(Convert.ToString(Item)) + PartNo + Part;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustEnqDrawingNo";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustEnqDrawingNo\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }

        private void GrdCustEnq_Leave(object sender, EventArgs e)
        {

        }

        private void GrdCustEnq_CellLeave(object sender, DataGridViewCellEventArgs e)
        {
            //if (StrAction == "AttachedUpload")
            //{
            DataTable dt = BL.selectNPDFR("FR", "", Convert.ToString(GrdCustEnq.CurrentRow.Cells[0].Value), "", "");

            if (dt.Rows.Count > 0)
            {
                if (Convert.ToInt32(dt.Rows[0]["Count"]) > 0)
                {
                    MessageBox.Show("Already Exists", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            //}


        }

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
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Feasibility";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Feasibility\\" + fileName + "." + sps.Last();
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
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Feasibility";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\Feasibility\\" + fileName + "." + sps.Last();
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

        private void button4_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 4]);
                string item = TxtInnerPartCode.Text + "-" + i;
                FileCopy(Path, item);
                FlexDwgExcel[i, 4] = Convert.ToString(UplodeFile);
            }
            if (BtnSubmit.Text == "&Submit")
            {
                InnerDataDelcomAtt(DtData7);
            }
            else
            {
                InnerDataDel(DtData7);
            }
            //if (BtnUpload.Text == "&AttachedUpload")
            //{
            //    if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
            //    {
            //        DisplayEnquiryUpload();
            //    }
            //    else if (BtnSubmit.Text == "&Update")
            //    {
            //        DisplayEnquiryFeasibility();
            //    }

            DataRow DRowUpload = null;
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                DRow7 = DtData7.NewRow();
                DRow7["InnEnquiryNo"] = TxtInnEnq.Text;
                DRow7["InnEnquiryDate"] = TxtInnEnqDate.Text;
                DRow7["InnCustomerCode"] = TxtInnerCustCode.Text;
                DRow7["InnCustomerName"] = TxtInnerCustName.Text;
                DRow7["InnPartCode"] = TxtInnerPartCode.Text;
                DRow7["InnPartName"] = TxtInnerPartName.Text;
                DRow7["DocNo"] = Convert.ToString(FlexDwgExcel[i, 1]);
                DRow7["DocName"] = "";
                DRow7["DocUpload"] = Convert.ToString(FlexDwgExcel[i, 4]);
               
                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }
            if (Convert.ToString(DtData7.Rows[0]["DocNo"]) != "")
            {
                if (DtData7.Rows.Count > 0)
                {

                    LblAttachment.Visible = true;
                    LblAttachment.Text = DtData7.Rows.Count + " Attachment Available";
                    LblAttachment.ForeColor = Color.Green;
                }
            }
            else
            {
                LblAttachment.Visible = true;
                LblAttachment.Text = "Attachment Not Available";
                LblAttachment.ForeColor = Color.Red;
            }
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);

            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;
            groupBox3.Visible = false;
            groupBox3.SendToBack();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            TbCtrlAPQP.Visible = true;
            groupBox1.Visible = true;
            groupBox2.Visible = false;
            groupBox3.Visible = false;
            FlexDwgExcel.Rows.Count = 1;
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
        //    //if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 2)
        //    //{

        //    //    if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
        //    //    {
        //    //        DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
        //    //        if (result == DialogResult.OK) // Test result.
        //    //        {
        //    //            string file = openFileDialog1.FileName;
        //    //            String filename = DialogResult.ToString();
        //    //            GrdFeasibilityRev.CurrentRow.Cells[4].Value = file;
        //    //            FileExtension = Path.GetExtension(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));


        //    //        }
        //    //    }
        //    }


        //    else if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 3)
        //    {

        //        if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
        //        {
        //            //if (BtnSubmit.Text == "&Update")
        //            //{
        //            if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value) != "")
        //            {
        //                System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
        //            }
        //            //   }
        //        }

        //    }
        }

        private void GrdFeasibilityRev_KeyDown(object sender, KeyEventArgs e)
        {

            //try
            //{
            //    if (e.KeyCode == Keys.Enter)
            //    {
            //        e.SuppressKeyPress = true;
            //        SW.SWGridLastColRowGen(GrdFeasibilityRev, 0, 13);
            //    }
            //    if (e.KeyCode == Keys.F2)
            //    {

            //        SW.STRowDelete(GrdFeasibilityRev);
            //    }
            //    if (e.KeyCode == Keys.F3)
            //    {
            //        DataGridViewRow DataGrid = new DataGridViewRow();
            //        GrdCustEnq.Rows.Insert(GrdFeasibilityRev.CurrentRow.Index, DataGrid);
            //    }
            //    SW.SWRowHeaderNo(GrdFeasibilityRev);
            //    SW.CopyAndPaste(GrdFeasibilityRev, e);
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void GrdEquipReq_KeyDown_1(object sender, KeyEventArgs e)
        {
            //int selectedRow = GrdEquipReq.Row;

            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}
            //if (e.KeyCode == Keys.F1)
            //{
            //    if (GrdEquipReq.ColSel == 1)
            //    {
            //        //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //        //RevPop.Show(this);
            //        Callsearch("Equipment");
            //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //        FrmV.Show(this);
            //    }

            ////}
            //if (e.KeyCode == Keys.F2)
            //{
            //    if (GrdEquipReq.Rows.Count > 1)
            //    {
            //        SW.C1RowDelete(GrdEquipReq);
            //        SW.SWRowHeaderNocomp(GrdEquipReq);
            //    }
            //}
            //else if (e.KeyCode == Keys.F3)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.C1RowInsert(GrdEquipReq);
            //    SW.SWRowHeaderNocomp(GrdEquipReq);
            //}
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //    SW.SWFlexLastColRowGen(GrdEquipReq, GrdEquipReq.Cols.Count, 13);
            //    SW.SWRowHeaderNocomp(GrdEquipReq);
            //}
        }



        private void GrdItemsReq_Leave(object sender, EventArgs e)
        {
            //DataTable GrdData = GrdItemsReq.DataSource as DataTable;

            //DtData8.Rows.Clear();




            //for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
            //{
            //    if (Convert.ToString(GrdItemsReq[i + 1, 3]) == "BoughtOut")
            //    {
            //        DRow = DtData.NewRow();
            //        DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
            //        DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);

            //        DtData.Rows.Add(DRow);
            //        DtAllocate = DtData;
            //    }
            //}


            if (GrdItemsReq.ColSel == 3)
            {
                if (ColorCount == 0)
                {
                    CheckFeasibilty.Checked = true;
                    if (CheckFeasibilty.Checked == true)
                    {

                        LabFeasibility.Visible = true;
                        LabFeasibility.Text = "Feasible";
                        LabFeasibility.ForeColor = Color.Green;
                    }
                }
                else
                {
                    CheckFeasibilty.Checked = false;
                    LabFeasibility.Visible = true;
                    LabFeasibility.Text = "Not Feasible";
                    LabFeasibility.ForeColor = Color.Red;
                }
            }
        }

        private void GrdItemSourcing_Click(object sender, EventArgs e)
        {

        }

        private void GrdItemSourcing_DoubleClick(object sender, EventArgs e)
        {
            //int selectedRow = GrdItemSourcing.Row;
            //int CurrentRow = FlexGrdAAPQP.Row;

            //if (GrdItemSourcing.ColSel == 1)
            //{

            //    Callsearch("FR");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //    //FeasibilityRevPOP RevPop = new FeasibilityRevPOP(DtData8);
            //    // RevPop.Show(this);
            //}
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedTab.Text == "Item Sourcing" || tabControl1.SelectedTab.Text == "Machinery / Equipment Requirement")
            {
                String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
                DtData.Rows.Clear();
                for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
                {
                    //DtData.Rows.Clear();
                    DRow = DtData.NewRow();
                    DRow["EntryNo"] = Convert.ToString(com);
                    DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
                    DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);
                    DRow["Availability"] = Convert.ToString(GrdItemsReq[i + 1, 3]);
                    DRow["Remarks"] = Convert.ToString(GrdItemsReq[i + 1, 4]);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DtData.Rows.Add(DRow);
                    TxtPreparedBy.Text = MdlAuto.StrUserName;
                    //DtData.Rows.Clear();
                }

                DataTable dt = BL.selectNPDFR("FR", DtData, DtData2);

            }


              //else if (tabControl1.SelectedTab.Text == "Machinery / Equipment Requirement")
            //{
            //    String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
            //    for (int i = 0; i < GrdItemsReq.Rows.Count - 1; i++)
            //    {
            //        DRow = DtData.NewRow();
            //        DRow["EntryNo"] = Convert.ToString(com);
            //        DRow["Description"] = Convert.ToString(GrdItemsReq[i + 1, 1]);
            //        DRow["Requirement"] = Convert.ToString(GrdItemsReq[i + 1, 2]);
            //        DRow["Availability"] = Convert.ToString(GrdItemsReq[i + 1, 3]);
            //        DRow["Remarks"] = Convert.ToString(GrdItemsReq[i + 1, 4]);
            //        DRow["SINo"] = Convert.ToInt32(i + 1);
            //        DtData.Rows.Add(DRow);
            //    }

              //    DataTable dt = BL.selectNPDFR("FR", DtData);

              //}

            else if (tabControl1.SelectedTab.Text == "OutSourcing Process" || tabControl1.SelectedTab.Text == "Mould / Dies Requirement" || tabControl1.SelectedTab.Text == "Production Capacity" || tabControl1.SelectedTab.Text == "TestEquipment / Instrument Required")
            {
                String com = TxtLocationCode.Text + TxtEntryNo.Text + '/' + TxtAccYear.Text;
                DtData2.Rows.Clear();
                //for (int i = 0; i < GrdEquipReq.Rows.Count - 1; i++)
                //{
                //    //DtData2.Rows.Clear();
                //    DRow2 = DtData2.NewRow();
                //    DRow2["EntryNo"] = Convert.ToString(com);
                //    DRow2["ProcessesIdentified"] = Convert.ToString(GrdEquipReq[i + 1, 1]);
                //    DRow2["EquipmentReq"] = Convert.ToString(GrdEquipReq[i + 1, 2]);
                //    DRow2["Available"] = Convert.ToString(GrdEquipReq[i + 1, 3]);
                //    DRow2["Remarks"] = Convert.ToString(GrdEquipReq[i + 1, 5]);
                //    DRow2["SINo"] = Convert.ToInt32(i + 1);
                //    DtData2.Rows.Add(DRow2);
                //    //DtData2.Rows.Clear();

                //}

                DataTable dt = BL.selectNPDFR("Machinery", DtData, DtData2);

            }
       

        }

        
           

        private void GrdEquipReq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdEquipReq.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("Equipment");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void GrdOutSourcing_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdOutSourcing.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("Machinery");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void GrdDiesReq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdDiesReq.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("Mould");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void GrdProdCapacity_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdProdCapacity.ColSel == 1)
            //{
            //    SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    RevPop.Show(this);
            //    Callsearch("ProductionCapacity");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void GrdInstReq_DoubleClick(object sender, EventArgs e)
        {
            //if (GrdInstReq.ColSel == 1)
            //{
            //    //SWOT_MFG.FeasibilityRevPOP RevPop = new SWOT_MFG.FeasibilityRevPOP(DtData8);
            //    //RevPop.Show(this);
            //    Callsearch("TestReq");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.Show(this);
            //}
        }

        private void CmbProduction_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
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

        private void TxtELocation_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("EditLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.Show(this);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditLocation");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtELocation_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditLocation");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_DoubleClick(object sender, EventArgs e)
        {
            try
            {

                Callsearch("EditPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtEPartNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditPartNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEPartNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditPartNo");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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

                Callsearch("EditCustomer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.Show(this);


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtECustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditCustomer");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtECustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("EditCustomer");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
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
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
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
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void GrdItemsReq_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            //if (GrdItemsReq.ColSel == 1)
            //{
            //    Callsearch("Description");
            //    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
            //    FrmV.ShowDialog(this);
            //}
            
        }

        private void GrdItemsReq_KeyPress(object sender, KeyPressEventArgs e)
        {
            try
            {
                //if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                //{
                //    if (GrdItemsReq.ColSel == 1)
                //    {
                //        Callsearch("Description");
                //        SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FeasibilityReviewRep");
                //        FrmV.ShowDialog(this);
                //        e.Handled = true;
                //    }
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

    

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 2)
            {
                if (Convert.ToString(TxtAEnquiryNo.Text) != "")
                {
                    DialogResult result = openFileDialog2.ShowDialog();
                    if (result == DialogResult.OK)
                    {
                        string file = openFileDialog2.FileName;
                        String filename = DialogResult.ToString();
                        FlexDwgExcel[selectedRow, 4] = file;
                        FileExtension = Path.GetExtension(Convert.ToString(FlexDwgExcel[selectedRow, 4]));
                    }
                }
            }
            if (FlexDwgExcel.ColSel == 3)
            {
                if (Convert.ToString(TxtEnqNo.Text) != "")
                {
                    if (Convert.ToString(FlexDwgExcel[selectedRow, 4]) != "")
                    {
                        DataSet DS = new DataSet();
                        DS = BL.Salessettingscreen("Selecthd", "");
                        int row = DS.Tables[0].Rows.Count;
                        if (row > 0)
                        {
                            if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                            {
                                string PAth = Convert.ToString(FlexDwgExcel[selectedRow, 4]);
                                string targetURL = "http:" + PAth;
                                System.Diagnostics.Process.Start(targetURL);
                            }
                            else
                            {
                                System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 4]));
                            }
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexDwgExcel[selectedRow, 4]));
                        }
                    }
                }
            }
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    //SW.SWRowHeaderNocomp(FlexUpload);
                }
            }
            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                //SW.SWRowHeaderNocomp(FlexUpload);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }
        }

        private void GrdItemsReq_Click(object sender, EventArgs e)
        {
            if (GrdItemsReq.ColSel == 3)
            {
                int CurRow = GrdItemsReq.RowSel;
                if (GrdItemsReq.Rows.Count > 0)
                {                   
                            int Critia;
                            if (SW.SWGet_Name("Criteria", "Tbl_FeasibilityReg", "Description", Convert.ToString(GrdItemsReq[CurRow, 1])) != "")
                            {
                                Critia = Convert.ToInt32(SW.SWGet_Name("Criteria", "Tbl_FeasibilityReg", "Description", Convert.ToString(GrdItemsReq[CurRow, 1])));
                            }
                            else
                            {
                                Critia = 0;
                            }
                           
                            if (Critia == 1)
                            {
                                if (Convert.ToString(GrdItemsReq[CurRow, 3]) == "No")
                                {
                                    GrdItemsReq[CurRow, 3] = "Yes";
                                    if (ColorCount > 0)
                                    {
                                        ColorCount -= 1;

                                    }
                                }
                                else
                                {
                                    GrdItemsReq[CurRow, 3] = "No";
                                    ColorCount += 1;
                                    
                                }

                            }
                            else
                            {

                                if (Convert.ToString(GrdItemsReq[CurRow, 3]) == "No")
                                {
                                    GrdItemsReq[CurRow, 3] = "Yes";
                                }
                                else
                                {
                                    GrdItemsReq[CurRow, 3] = "No";  
                                }
                            }
                }
            }
            if (GrdItemsReq.ColSel == 3)
            {
                Feasibility += 1;
            }

        }

        private void GrdItemsReq_AfterEdit(object sender, RowColEventArgs e)
        {

        }

        private void GrdItemsReq_AfterEdit_1(object sender, RowColEventArgs e)
        {
            //if (GrdItemsReq.ColSel == 3)
            //{
            //    if (ColorCount == 0)
            //    {
            //        CheckFeasibilty.Checked = true;
            //        if (CheckFeasibilty.Checked == true)
            //        {

            //            LabFeasibility.Visible = true;
            //            LabFeasibility.Text = "Feasibility Done";
            //            LabFeasibility.ForeColor = Color.Green;
            //        }
            //    }
            //    else
            //    {
            //        CheckFeasibilty.Checked = false;
            //        LabFeasibility.Visible = true;
            //        LabFeasibility.Text = "Feasibility Not Done";
            //        LabFeasibility.ForeColor = Color.Red;
            //    }
            //}
        }

        private void GrdItemsReq_LeaveCell(object sender, EventArgs e)
        {
            if (GrdItemsReq.ColSel == 3)
            {
                if (ColorCount == 0)
                {
                    CheckFeasibilty.Checked = true;
                    if (CheckFeasibilty.Checked == true)
                    {

                        LabFeasibility.Visible = true;
                        LabFeasibility.Text = "Feasible";
                        LabFeasibility.ForeColor = Color.Green;
                    }
                }
                else
                {
                    CheckFeasibilty.Checked = false;
                    LabFeasibility.Visible = true;
                    LabFeasibility.Text = "Not Feasible";
                    LabFeasibility.ForeColor = Color.Red;
                }
            }
        }

        private void BtnBom_Click(object sender, EventArgs e)
        {
            EnquiryNo = Convert.ToString(TxtAEnquiryNo.Text);
            String PartNO = Convert.ToString(TxtPartNo.Text);
            FrmBomEnquiry ItemSpec = new FrmBomEnquiry(EnquiryNo, PartNO);
            ItemSpec.Dock = DockStyle.None;
            ItemSpec.Location = new Point(1, 0);
            ItemSpec.StartPosition = FormStartPosition.CenterParent;
            ItemSpec.Show();
            ItemSpec.BringToFront();
        }


    
     

       
    }
}
       
        



    
        

    