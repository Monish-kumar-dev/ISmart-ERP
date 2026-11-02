using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using C1.Win.C1FlexGrid;
using System.Data.OleDb;
using System.IO;
using System.Data.SqlClient;
namespace SWOT_MFG
{
    public partial class CustEnquiry : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        DbLayer db = new DbLayer();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        int _intIncNo;
        String TmpInc;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        SqlCommand cmd;
        String FilePath = "";
        String UplodeFile = "";
        DataTable dt = new DataTable();
        DataTable DtInsert = new DataTable();
        DataTable DtData1 = new DataTable();
        DataTable DtData = new DataTable();
        DataTable DtData3 = new DataTable();
        DataTable DtAllocate3 = new DataTable();
        DataTable DtData4 = new DataTable();
        DataTable DtAllocate4 = new DataTable();
        DataTable DtDataCom = new DataTable();
        DataTable DtAllocateCom = new DataTable();
        DataRow DRow1;
        DataRow DRow3;
        DataRow DRow4 = null;
        DataRow DRowCom = null;
        SqlDataAdapter sda;
        SqlDataReader dr;
        string FileExtension = "";
        string Approve = "";

        public CustEnquiry(string EnquiryNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtPreparedby.Text = MdlAuto.StrUserName;
            StrAction = "Save";
            SW.SWFormButtonStatus(this, "Save");
            if (!String.IsNullOrEmpty(EnquiryNo))
            {

                string sp = (Convert.ToString(EnquiryNo));
                Approve = "1";
                String SLocCode = SW.SWGet_Name("LocationCode", "Tbl_EnquiryHD", "EnquiryNo", sp);
                
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtEnquiryNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(SLocCode.ToString().Length));
                TxtAccYear.Text = sps[1];
   
                BtnSubmit.Text = "&Update";
                StrAction = "Update";

                DisplayHeaderTable(EnquiryNo);
                DisplayDtTable(EnquiryNo);
                DisplayTermsTable(EnquiryNo);
                DisplayRiskTable(EnquiryNo);
                DisplayInnerTable(EnquiryNo);
                DisplayExcelTable(EnquiryNo);
               DisplayExcelTableCom(EnquiryNo); 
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

        private void CodeGen()
        {
            _intIncNo = SW.SWGetMaxCode("Tbl_EnquiryHd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
            TxtEnquiryNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            TxtEnqDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
            TxtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            TxtIncMat.Text = TmpInc;
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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



        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }

            int chk1 = 0;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtData1 = new DataTable();
            DataTable DtData2 = new DataTable();
            DataTable DtAllocate = new DataTable();
                      DataTable DtAllocate1 = new DataTable();
                      DataTable DtAllocate2 = new DataTable();
            string com = TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EnquiryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("NewPart", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Uom", typeof(string)));
            DtData.Columns.Add(new DataColumn("Quantity", typeof(double)));
            DtData.Columns.Add(new DataColumn("Spec", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(String)));
            DtData.Columns.Add(new DataColumn("TargetRate", typeof(double)));
            DtData.Columns.Add(new DataColumn("SINo", typeof(int)));
            DtData.Columns.Add(new DataColumn("UserId", typeof(string)));
            DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));
            DtData.Columns.Add(new DataColumn("Category", typeof(string)));
            DtData.Columns.Add(new DataColumn("CategoryType", typeof(string)));
           // DtData.Columns.Add(new DataColumn("EntryDatetime", typeof(DateTime)));

            DataRow DRow1 = null;
            DtData1.Columns.Add(new DataColumn("EnquiryNo", typeof(string)));
            DtData1.Columns.Add(new DataColumn("TermsandCondition", typeof(string)));
            DtData1.Columns.Add(new DataColumn("SINo", typeof(string)));
   

            DataRow DRow2 = null;
            DtData2.Columns.Add(new DataColumn("EnquiryNo", typeof(string)));
            DtData2.Columns.Add(new DataColumn("Risk", typeof(string)));
            DtData2.Columns.Add(new DataColumn("SINo", typeof(string)));
         
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count -1; i++)
            {
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]) != "")
                {
                    DRow = DtData.NewRow();
                    String ch1 = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                    FlexGrdCustEnquiry[i + 1, 11] = Convert.ToString(com);
                    DRow["EnquiryNo"] = FlexGrdCustEnquiry[i + 1, 11];
                    if (ch1 == null || Convert.ToBoolean(FlexGrdCustEnquiry[i + 1, 1]) == false)
                    {
                        chk1 = 0;
                    }
                    else
                    {
                        chk1 = 1;
                    }
                    DRow["NewPart"] = Convert.ToInt32(chk1);
                    DRow["PartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);
                    DRow["PartName"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 3]);
                    DRow["Quantity"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 5]);
                    DRow["UOM"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 4]);
                    DRow["Category"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 6]);
                    DRow["CategoryType"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 7]);
                    DRow["TargetRate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 9]);
                    DRow["Remarks"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 12]);
                    DRow["SINo"] = Convert.ToInt32(i + 1);
                    DRow["UserId"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 13]);
                    DRow["EntryDatetime"] = SW.SWDateNow();
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
                SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
            }

            for (int i = 0; i < FlxGrdCustItemMap.Rows.Count - 1; i++)
            {
                
                    DRow1 = DtData1.NewRow();

                    DRow1["EnquiryNo"] = Convert.ToString(com);
                    DRow1["TermsandCondition"] = Convert.ToString(FlxGrdCustItemMap[i + 1, 1]);
                    DRow1["SINo"] = Convert.ToInt32(i + 1);

                    DtData1.Rows.Add(DRow1);
                    DtAllocate1 = DtData1;
              
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }

            for (int i = 0; i < FlexRisk.Rows.Count - 1; i++)
            {
               

                    DRow2 = DtData2.NewRow();  
                    DRow2["EnquiryNo"] = Convert.ToString(com);
                    DRow2["Risk"] = Convert.ToString(FlexRisk[i + 1, 1]);
                    DRow2["SINo"] = Convert.ToInt32(i + 1);

                    DtData2.Rows.Add(DRow2);
                    DtAllocate2 = DtData2;
               
                SW.SWRowHeaderNocomp(FlexRisk);
            }
            DtAllocate3 = DtData3;
            DtAllocate4 = DtData4;
            DtAllocateCom = DtDataCom;
                DtInsert = BL.CustEnqHdinsert(com.ToString(), TxtEnqDate.Text, TxtEnquiryNo.Text, TxtAccYear.Text,
                TxtCustomerCode.Text, TxtCustomerName.Text, TxtCustEnqNo.Text, TxtCustEnqDate.Text, TxtDueDate.Text,
                TxtContactPerson.Text, CmbEnqType.Text, TxtDelivery.Text, TxtPayTerm.Text, Type,
                SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
                DtAllocate, TxtEnqRemark.Text, TxtPreparedby.Text, CmbCustomer.Text, TxtLocationCode.Text, CboEType.Text, CmpQuotation.Text,
                DtAllocate1, DtAllocate2, DtAllocate3, DtAllocate4, TxtReasion.Text, TxtBussinessVertical.Text, DtAllocateCom, CmbType.Text);

                //Error Status
                ErrorResult = BL.checkErrorinDatatable(DtInsert);

                if (ErrorResult == "No Error")
                {
                    MessageBox.Show("" + "'" + TxtEnquiryNo.Text + "'" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //if (MessageBox.Show("Do you want Print the Report", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    //{
                    //    string strFormula = "({Tbl_EnquiryHd.EnquiryNo} = '" + com.ToString() + "')";
                    //    FrmRptView frmrep1 = new FrmRptView("Reports\\CustomerEnquiry.rpt", strFormula, "all", "", "", 0, "");
                    //    frmrep1.Show();

                    //}
                    DtData.Rows.Clear();
                    DtData1.Rows.Clear();
                    DtData2.Rows.Clear();
                    DtData3.Rows.Clear();
                    DtData4.Rows.Clear();
                    DtDataCom.Rows.Clear();
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    FlxGrdCustItemMap.Rows.Count = 1;
                    FlexRisk.Rows.Count = 1;
                    FlexDwgExcel.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 1;
                    LblAttachment.Visible = false;
                    SW.SWCntrlsClear(this);
                    SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                    StrAction = "Save";
                    SW.SWFormButtonStatus(this, "Save");
                    FillGrid("FillGrid");
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                    TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    FlexGrdCustEnquiry.Rows.Count = 2;
                    TxtLocationCode.Focus();
                    TxtPreparedby.Text = MdlAuto.StrUserName;
                    if (Approve == "1")
                    {
                        this.Close();
                        CustomerEnquiryAssigning PurIndent = new CustomerEnquiryAssigning();
                        PurIndent.Dock = DockStyle.None;
                        PurIndent.Location = new Point(1, 0);
                        PurIndent.StartPosition = FormStartPosition.CenterParent;
                        PurIndent.Show();
                        PurIndent.BringToFront();

                    }
                }
                else
                {
                    MessageBox.Show("Error Result :" + ErrorResult.ToString());
                }
            
        }


        private void FillGrid(string Event)
        {
            //FlexEditEnquiry.Rows.Count = 1;

            if (Event == "FillGrid")
            {
                dt = BL.SelectCustEnq("FillGrid", MdlAuto.StrAccYear,"","", "", "", "","");
            }

            if (Event == "Get")
            {
                dt = BL.SelectCustEnq("Get", TxtSEnquiryNo.Text, MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "");

            }
            else if (Event == "FillGrid1")
            {
                dt = BL.SelectCustEnq("FillGrid1", TxtSEnquiryNo.Text, MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text);
            }

            FillData(dt, Event);
        }
        private void FillData(DataTable dt, String Event)
        {
            try
            {
                //FlexEditEnquiry.Rows.Count = 1;
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    FlexEditEnquiry.DataSource = dt;
                    SW.SWRowHeaderNocomp(FlexEditEnquiry);
                   /* for (int i = 0; i < row; i++)
                    {
                        FlexEditEnquiry.Rows.Add();
                        if (Event == "FillGrid1")
                        {
                            FlexEditEnquiry[i + 1, 0] = dt.Rows[i]["RowNumber"].ToString();
                        }
                        FlexEditEnquiry[i + 1, 1] = dt.Rows[i]["EnquiryNo"].ToString();
                        FlexEditEnquiry[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["EnquiryDate"]).ToString("dd/MM/yyyy");
                        FlexEditEnquiry[i + 1, 3] = dt.Rows[i]["CustomerCode"].ToString();
                        //FlexEditEnquiry[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Convert.ToString(FlexEditEnquiry[i + 1, 3]));
                        FlexEditEnquiry[i + 1, 4] = dt.Rows[i]["CustomerName"].ToString();
                    }*/
                }
                else
                {
                    FlexEditEnquiry.DataSource = dt;
                    FlexEditEnquiry.Refresh();
                }


                //if (Event != "FillGrid1")
                //{
                //    SW.SWRowHeaderNocomp(FlexEditEnquiry);
                //}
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
                    case "Filter1":
                        TxtSEnquiryNo.Text = FrmViewNew.listvar;
                        TxtSEnquiryNo.ForeColor = Color.Black;
                        break;
                    case "Filter2":
                        TxtSCustCode.Text = FrmViewNew.listvar;
                        TxtSCustCode.ForeColor = Color.Black;
                        break;
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                        string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                        TxtPreparedby.Text = EmployeeName;
                        CmbCustomer.Focus();
                        break;
                    case "Terms":
                        int RowCount1 = FlxGrdCustItemMap.Rows.Count;
                        if ((FlxGrdCustItemMap.Row + 1) == RowCount1)
                        {

                            if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                            {
                                RowCount1 = FlxGrdCustItemMap.Rows.Count;
                                FlxGrdCustItemMap[RowCount1 - 1, 1] = FrmViewNew.listvar;
                            }
                            else
                            {
                                MessageBox.Show("This Terms & Condition Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                        }
                        else
                        {
                            int selectRow1 = FlxGrdCustItemMap.Row;
                            if (SW.SWFlexGridCheckReapted(FlxGrdCustItemMap, FrmViewNew.listvar, 1))
                            {
                                FlxGrdCustItemMap[selectRow1, 1] = FrmViewNew.listvar;
                            }
                            else
                            {
                                MessageBox.Show("This Data Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                        }
                        break;
                    case "Customer":
                        TxtCustomerCode.Text = FrmViewNew.listvar;
                        TxtCustomerName.Text = FrmViewNew.ListSubVar;
                        string BV = SW.SWGet_Name("BusinessVertical", "Tbl_CustomerHt", "CustomerCode", FrmViewNew.listvar);
                        TxtBussinessVertical.Text = SW.SWGet_Name("BusinessVerticalName", "Tbl_businessVertical", "BusinessVerticalCode", BV);
                        TxtCustEnqNo.Focus();
                        break;
                    case "Part":                        
                        int CurRow = FlexGrdCustEnquiry.RowSel;
                        if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.listvar, 2))
                        {
                            // GrdflxSuppPrice.Rows.Add();
                            FlexGrdCustEnquiry[CurRow, 2] = FrmViewNew.listvar;
                            FlexGrdCustEnquiry[CurRow, 3] = FrmViewNew.ListSubVar;
                            FlexGrdCustEnquiry[CurRow, 4] = FrmViewNew.ListSubVar1;
                        }
                        else
                        {
                            MessageBox.Show("This Item Already Exist", SW.strCompanyName);
                        }
                    FlexGrdCustEnquiry.Col = 5;
                    SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                    break;
                    case "PrePare":
                    TxtContactPerson.Text = FrmViewNew.ListSubVar;
                    TxtContactPerson.ForeColor = Color.Black;
                        break;
                    case "UOMMaster":
                        CurRow = FlexGrdCustEnquiry.RowSel;
                        if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.listvar, 1))

                        {
                            FlexGrdCustEnquiry[CurRow, 4] = FrmViewNew.listvar;                         
                        }                        
                        SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        FlexGrdCustEnquiry.Col = 5;
                        break;
                    case "Category":
                        CurRow = FlexGrdCustEnquiry.RowSel;
                        //if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.listvar, 1))
                        //{
                            FlexGrdCustEnquiry[CurRow, 6] = FrmViewNew.listvar;
                        //}
                            SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                            //FlexGrdCustEnquiry.Col = 7;
                        break;     
                        //int RowCount = FlexGrdCustEnquiry.Rows.Count;
                        //if ((FlexGrdCustEnquiry.Row + 1) == RowCount)
                        //{                            
                        //    if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.listvar, 4))
                        //    {
                        //        RowCount = FlexGrdCustEnquiry.Rows.Count;
                        //        FlexGrdCustEnquiry[RowCount - 1, 4] = FrmViewNew.listvar;                                
                        //    }                           
                        //    SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        //    FlexGrdCustEnquiry.Col = 5;
                        //}
                        //else
                        //{
                        //    int selectedRow = FlexGrdCustEnquiry.Row;                            
                        //    FlexGrdCustEnquiry[selectedRow, 4] = FrmViewNew.ListSubVar1;                                                          
                        //    SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                        //    FlexGrdCustEnquiry.Col = 5;
                        //}
                        //break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Location":
                    SW.SWComSearch("MarketingCallsearch", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                    break;
                case "Customer":
                    if (CmbCustomer.Text == "CUSTOMER")
                    {
                        SW.SWComSearch("MarketingCallsearch", "CUSTENQUIRY", "Customer", CmbCustomer.Text, "", "", "", "", "", "", "", "");
                    }
                    else
                    {
                        SW.SWComSearch("MarketingCallsearch", "CUSTENQUIRYNEW", "Customer", "", "", "", "", "", "", "", "", "");
                    }
                    break;
                case "Part":
                    SW.SWComSearch("MarketingCallsearch", "PARTENQUIRY", "Part", "", "", "", "", "", "", "", "", "");
                    break;
                case "Filter1":
                    SW.SWComSearch("MarketingCallsearch", "ENQUIRYFILTER1", "Filter1", MdlAuto.StrAccYear, TxtSCustCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                    break;
                case "Filter2":
                    SW.SWComSearch("MarketingCallsearch", "ENQUIRYFILTER2", "Filter2", MdlAuto.StrAccYear, TxtSEnquiryNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "");
                    break;
                case "PrePare":
                    if (MdlAuto.CompanyName == "METALLIC BELLOWS (INDIA) PVT.LTD.")
                    {
                        SW.SWComSearch("MarketingCallsearch", "PREPAREENQUIRYENQ", "PrePare", "", "", "", "", "", "", "", "", "");
                        break;
                    }
                    else
                    {
                        SW.SWComSearch("MarketingCallsearch", "PREPAREENQUIRYENQOTHERS", "PrePare", "", "", "", "", "", "", "", "", "");
                        break;
                    }
                case "UOMMaster":
                    SW.SWComSearch("MarketingCallsearch", "UOM", "UOMMaster", "", "", "", "", "", "", "", "", "");
                    break;
                      case "Category":
                    SW.SWComSearch("MarketingCallsearch", "Category", "Category", "", "", "", "", "", "", "", "", "");
                    break;
                      case "Terms":
                    SW.SWComSearch("MarketingCallsearch", "Terms", "Terms", "", "", "", "", "", "", "", "", "");
                    break;

            }

        }

          private void TxtCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
          {
              try
              {
                  if (CmbCustomer.Text != "")
                  {
                     
                          //TxtCustomerCode.ReadOnly = true;
                          if (BtnSubmit.Text == "&Submit")
                          {
                              Callsearch("Customer");
                              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                              FrmV.Show(this);
                              e.Handled = true;
                          }
                    
                      //else
                      //{
                      //    TxtCustomerCode.ReadOnly = false;
                      //    e.Handled = false;
                      //}
                  }
                  else
                  {
                      MessageBox.Show("Select The CustomerType");
                  }
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void TxtCustomerCode_KeyDown(object sender, KeyEventArgs e)
          {
              try
              {
                  if (CmbCustomer.Text != "")
                  {
                     
                          int keyCode = (int)Keys.F1;
                          if ((int)e.KeyCode == keyCode)
                          {
                              //TxtCustomerCode.ReadOnly = true;
                              if (BtnSubmit.Text == "&Submit")
                              {
                                  Callsearch("Customer");
                                  SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                                  FrmV.Show(this);
                              }
                          }
                     
                  }
                  else
                  {
                      MessageBox.Show("Select The CustomerType");
                  }

              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void TxtCustomerCode_DoubleClick(object sender, EventArgs e)
          {
              try
              {
                  if (CmbCustomer.Text != "")
                  {
                     
                          //TxtCustomerCode.ReadOnly = true;
                          if (BtnSubmit.Text == "&Submit")
                          {
                              Callsearch("Customer");
                              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                              FrmV.Show(this);
                          }
                     
                      //else
                      //{
                      //    TxtCustomerCode.ReadOnly = false;
                      //}
                  }
                  else
                  {
                      MessageBox.Show("Select The CustomerType");
                  }
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void TxtCustomerCode_Leave(object sender, EventArgs e)
          {
              try
              {
                  if (BtnSubmit.Text == "&Submit")
                  {
                      //if (CmbCustomer.Text == "TEMP")
                      //{
                      //    if (!SW.ChkRepeatData("Tbl_CustomerHt", "CustomerCode", TxtCustomerCode.Text) == true)
                      //    {
                      //        TxtCustomerCode.Clear();
                      //        TxtCustomerCode.Focus();
                      //    }
                      //}
                      //TxtCustomerCode.ReadOnly = true;
                      lblhelp2.Visible = false;
                  }
                  //if (CmbCustomer.Text == "CUSTOMER")
                  //{
                  //    TxtCustomerCode.ReadOnly = true;
                  //    lblhelp2.Visible = false;
                  //}
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void TxtCustomerCode_Enter(object sender, EventArgs e)
          {
              try
              {
                 
                      //TxtCustomerCode.ReadOnly = true;
                      if (BtnSubmit.Text == "&Submit")
                      {
                          lblhelp2.Visible = true;
                      }
             
                  //else
                  //{
                  //    TxtCustomerCode.ReadOnly = false;
                  //}
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void CustEnquiry_Load(object sender, EventArgs e)
          {
              SW.SetFunctionalrights("Marketing", "Customer Enquiry");
              StrAction = "Save";
              SW.SWFormButtonStatus(this, "Save");
              SW.SWFormColor(this);
              SW.SWLabelColor(this);
              SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
              SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
              SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
              SW.SWRowHeaderNocomp(FlexRisk);
             
              SW.SWRowHeaderNocomp(FlexDwgExcel);
              TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
              
                //String com;
                //com = TxtEnqDate.Text;
                //DataTable dst = new DataTable();
                //SqlConnection con1 = SW.SwotConnection();
                //DataSet DS = new DataSet();
                //SqlDataAdapter SDA = new SqlDataAdapter("select a.* from DAYSADDNOWK('" + TxtEnqDate.Text + "' , '" + 3 + "') a", con1);
                //SDA.Fill(DS);
                //if (DS.Tables[0].Rows.Count > 0)
                //{
                //    TxtDueDate.Text = DS.Tables[0].Rows[0].ToString();
                //}

                DataTable dst = new DataTable();
                dst = BL.SelectCustEnq("DayWithouTSunday", TxtEnqDate.Text, "3", "", "", "", "", "");
                if (dst.Rows.Count > 0)
                {
                    if (Convert.ToString(dst.Rows[0]["duedate"]) == "")
                    {
                        TxtDueDate.Text = "";
                    }
                    else
                    {
                        TxtDueDate.Text = (Convert.ToDateTime(dst.Rows[0]["duedate"]).ToString("dd/MM/yyyy"));
                    }

                }

              //FlexGrdCustEnquiry.Cols[4].Editor = this.textBox1;
              SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
              WaterMark();
              new FormBorderizer(this.Controls);
              CmbPageSize.SelectedIndex = 0;
              this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
              Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
             // FillGrid("FillGrid1");
              FlexGrdCustEnquiry.Cols[5].Editor = this.textBox1;
              FlexGrdCustEnquiry.Cols[9].Editor = this.textBox2;
              FlexGrdCustEnquiry.Cols[7].Editor = this.CmpType;
              //TxtPageNo.Text = "1";
              TxtLocationCode.Focus();
              FlxGrdCustItemMap.Rows.Count = 2;
              FlexRisk.Rows.Count = 2;
            
            
              if (Approve != "1")
              {
                  CmpQuotation.Text = "To Quote";
                  if (CmpQuotation.Text == "Regretted")
                  {
                      label44.Visible = true;
                      TxtReasion.Visible = true;
                  }
                  else
                  {
                      label44.Visible = false;
                      TxtReasion.Visible = false;
                  }
                  //TxtPreparedby.Text = "Swot";
                  CboEType.Text = "Manufacturing";
                  CmbEnqType.Text = "Mail";
                  TxtPreparedby.Text = MdlAuto.StrUserName;
                  DataRow DRow3 = null;
                  DtData3.Columns.Add(new DataColumn("EnquiryNo", typeof(string)));
                  DtData3.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                  DtData3.Columns.Add(new DataColumn("PartNo", typeof(string)));
                  DtData3.Columns.Add(new DataColumn("PartName", typeof(string)));
                  DtData3.Columns.Add(new DataColumn("FielPath", typeof(string)));
                  DtData3.Columns.Add(new DataColumn("SINo", typeof(string)));


                  DtData4.Columns.Add(new DataColumn("EnquiryNo", typeof(string)));
                  DtData4.Columns.Add(new DataColumn("PartNo", typeof(string)));
                  DtData4.Columns.Add(new DataColumn("PartName", typeof(string)));
                  DtData4.Columns.Add(new DataColumn("Category", typeof(string)));
                  DtData4.Columns.Add(new DataColumn("Specification", typeof(string)));
                  DtData4.Columns.Add(new DataColumn("EnquirySpecification", typeof(string)));
                  DtData4.Columns.Add(new DataColumn("SINo", typeof(string)));

       
                  DtDataCom.Columns.Add(new DataColumn("EnquiryNo", typeof(string)));
                  DtDataCom.Columns.Add(new DataColumn("DrawingNo", typeof(string)));
                  DtDataCom.Columns.Add(new DataColumn("FielPath", typeof(string)));
                  DtDataCom.Columns.Add(new DataColumn("SINo", typeof(string)));

              }

          }

          private void FlexGrdCustEnquiry_KeyPress(object sender, KeyPressEventArgs e)
          {
              if (FlexGrdCustEnquiry.ColSel == 2)
              {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                  {
                      int CurRow = FlexGrdCustEnquiry.RowSel;                     
                          if ((Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "") || (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) != "True"))
                          {
                              Callsearch("Part");
                              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                              FrmV.ShowDialog(this);
                          }
                                                  

                  }
              }
              if (FlexGrdCustEnquiry.ColSel == 4)
              {
                 int CurRow = FlexGrdCustEnquiry.RowSel;                     
                      if (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "True")
                      {
                          Callsearch("UOMMaster");
                          SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                          FrmV.ShowDialog(this);
                      }
                  
              }
              if (FlexGrdCustEnquiry.ColSel == 6)
              {
                  Callsearch("Category");
                  SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                  FrmV.ShowDialog(this);
              }
          }

          private void FlexGrdCustEnquiry_KeyDown(object sender, KeyEventArgs e)
          {
              int keyCode = (int)Keys.F1;
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
              }
              if ((int)e.KeyCode == keyCode)
              {
                  if (FlexGrdCustEnquiry.ColSel == 2)
                  {
                          int CurRow = FlexGrdCustEnquiry.RowSel;                     
                          if ((Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "")||(Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) != "True"))
                          {                              
                            Callsearch("Part");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                            FrmV.ShowDialog(this);                              
                          }                          
                      
                  }
                  if (FlexGrdCustEnquiry.ColSel == 4)
                  {
                          int CurRow = FlexGrdCustEnquiry.RowSel;                     
                          if (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "True")
                          {
                              Callsearch("UOMMaster");
                              SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                              FrmV.ShowDialog(this);
                          }
                      
                  }
                  if (FlexGrdCustEnquiry.ColSel == 6)
                  {

                           Callsearch("Category");
                          SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                          FrmV.ShowDialog(this);
                      
                      
                  }
              }
              if (e.KeyCode == Keys.F2)
              {
                  int selectedRow = FlexGrdCustEnquiry.Row;
                  String DcNo, PartCode, PoNo, PlanNo;
                  PartCode = Convert.ToString(FlexGrdCustEnquiry[selectedRow, 2]);
                  if (FlexGrdCustEnquiry.Rows.Count > 1)
                  {
                      if (SW.ChkReverseData("This PartNo", "Tbl_Feasibility", "PartNo", PartCode, "", "", "Feasibility"))
                      {
                          SW.C1RowDelete(FlexGrdCustEnquiry);
                          SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);



                          //DcNo = Convert.ToString(FlexGrdCustEnquiry[selectedRow, 1]);
                          //PlanNo = Convert.ToString(FlexGrdCustEnquiry[selectedRow, 3]);
                          // PoNo = Convert.ToString(FlexGrdCustEnquiry[selectedRow, 6]);


                          InnerDataDelEcxelF2(DtData3, PartCode);
                          InnerDataDel1(DtData4);
                      }
                    
                  }
              }
              if (e.KeyCode == Keys.Delete)
              {
                  int Row = FlexGrdCustEnquiry.RowSel;
                  int Col = FlexGrdCustEnquiry.ColSel;

                  FlexGrdCustEnquiry.Clear(ClearFlags.Content, Row, Col);
              }

              else if (e.KeyCode == Keys.F3)
              {
                  SW.C1RowInsert(FlexGrdCustEnquiry);
                  SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
              }
              if (e.KeyCode == Keys.Enter)
              {
                  e.SuppressKeyPress = true;
                  SW.SWFlexLastColRowGen(FlexGrdCustEnquiry, FlexGrdCustEnquiry.Cols.Count, 13);
              }
          }

          private void InnerDataDelEcxelF2(DataTable DT1, String PartCode)
          {
              try
              {
                  //string VntInvNo = Convert.ToString(FlexGrdCustEnquiry[selectedRow, 2]);
                  int j = 0;
                  j = DT1.Rows.Count;
                  if ((j > 0))
                  {
                      while ((j > 0))
                      {
                          if ((DtData3.Rows[j - 1]["PartNo"].ToString() == PartCode))
                          {
                              DtData3.Rows.Remove(DtData3.Rows[j - 1]);
                          }
                          j -= 1;
                          j -= 1;
                      }
                  }
              }
              catch (Exception ex)
              {
                  MessageBox.Show(ex.Message.ToString());
              }
          }

          private void FlexGrdCustEnquiry_Enter(object sender, EventArgs e)
          {
              label17.Visible = true;
              label18.Visible = true;
              label19.Visible = true;  
          }

          private void FlexGrdCustEnquiry_Leave(object sender, EventArgs e)
          {
              label17.Visible = false;
              label18.Visible = false;
              label19.Visible = false;              
          }

          private void FlexGrdCustEnquiry_MouseDoubleClick(object sender, MouseEventArgs e)
          {
              
          }
          private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
          {
              TxtCustEnqDate.Text = Convert.ToDateTime(dateTimePicker1.Text).ToString("dd/MM/yyyy");
          }

          private void dateTimePicker2_ValueChanged(object sender, EventArgs e)
          {
              TxtDueDate.Text = Convert.ToDateTime(dateTimePicker2.Text).ToString("dd/MM/yyyy");
          }

          private void BtnSubmit_Click(object sender, EventArgs e)
          {
              if (BtnSubmit.Text == "&Submit")
              {
                  //CodeGen();
                  StrAction = "Save";
              }
              else
              {
                  StrAction = "Update";
                  //if (SW.ChkReverseData("This Enquiry No", "Tbl_QuotationHd", "EnquiryNo", Convert.ToString(TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text), "", "", "Customer Quotation"))
                  //{
                      StrAction = "Update";
                  //}
                  //else
                  //{
                  //    return;
                  //}
              }
              if ((SW.ValidateForm(this)))
              {
                  if ((SW.SWFlxGridValidate(FlexGrdCustEnquiry)))
                  {
                      if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                      {
                          ChangeRecord(StrAction);
                      }
                  }
              }
          }
          private void check()
          {
              for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
              {
                  if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 5]) == "")
                  {
                      FlexGrdCustEnquiry[i + 1, 5] = "0.00";
                  }
                  if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 9]) == "")
                  {
                      FlexGrdCustEnquiry[i + 1, 9] = "0.00";
                  }      
              }
          }

          private void FlexGrdCustEnquiry_AfterEdit(object sender, RowColEventArgs e)
          {
              check();
          }

          private void FlexGrdCustEnquiry_SetupEditor(object sender, RowColEventArgs e)
          {
              FlexGrdCustEnquiry.Cols[5].Editor = this.textBox1;
              FlexGrdCustEnquiry.Cols[9].Editor = this.textBox2;
              FlexGrdCustEnquiry.Cols[7].Editor = this.CmpType;
          }

          private void CustEnquiry_FormClosing(object sender, FormClosingEventArgs e)
          {
              SW.SetFunctionalrights("Marketing", "Customer Enquiry");
              //e.Cancel = true;
              //SW.SWCallSave(this, "EXIT");
              //SW.SWFormButtonStatus(this, "Exit");

              //SW.FormClosing(e);
              //this.Close();
              e.Cancel = true;
              SW.SWFormButtonStatus(this, "Exit");
          }

          private void BtnPrevious_Click(object sender, EventArgs e)
          {
              this.CurrentPageIndex = 1;
              TxtPageNo.Text = CurrentPageIndex.ToString();
              FillGrid("FillGrid1");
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

          private void BtnNext_Click(object sender, EventArgs e)
          {
              if (this.CurrentPageIndex < this.TotalPage)
              {
                  this.CurrentPageIndex++;
                  TxtPageNo.Text = CurrentPageIndex.ToString();
                  FillGrid("FillGrid1");
              }
          }

          private void BtnLast_Click(object sender, EventArgs e)
          {
              this.CurrentPageIndex = TotalPage;
              TxtPageNo.Text = CurrentPageIndex.ToString();
              FillGrid("FillGrid1");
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
              BtnShowAll.Focus();
          }

          private void TxtPageNo_TextChanged(object sender, EventArgs e)
          {
              if (FlexEditEnquiry.Rows.Count > 1)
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
          private void CalculateTotalPages(int PageSize)
          {
              DataTable dt = new DataTable();
              dt = BL.SelectCustEnq("FillGrid", MdlAuto.StrAccYear, "", "", "", "", "", "");
              int rowCount = dt.Rows.Count;
              this.TotalPage = rowCount / PageSize;
              if (rowCount % PageSize > 0) // if remainder is more than  zero 
              {
                  this.TotalPage += 1;
              }
          }

          private void TxtPageNo_Validated(object sender, EventArgs e)
          {
              if (Convert.ToDouble(FlexEditEnquiry.Rows.Count) > 2)
              {
                  if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                  {
                      SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                  }
              }
          }


          private void BtnProcess_Click(object sender, EventArgs e)
          {
              Emp();
              FillGrid("Get");
              WaterMark();
          }
          private void Emp()
          {
              if (TxtSEnquiryNo.Text == "Press F1 For Choose")
              {
                  TxtSEnquiryNo.Text = "";
              }
              if (TxtSCustCode.Text == "Press F1 For Choose")
              {
                  TxtSCustCode.Text = "";
              }
          }

          private void BtnShowAll_Click(object sender, EventArgs e)
          {
              FillGrid("FillGrid");
              SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
              DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
              WaterMark();
          }
          private void WaterMark()
          {
              TxtSCustCode.ForeColor = Color.LightGray;
              TxtSCustCode.Text = "Press F1 For Choose";
              this.TxtSCustCode.Leave += new System.EventHandler(this.TxtSCustCode_Leave);
              this.TxtSCustCode.Enter += new System.EventHandler(this.TxtSCustCode_Enter);

              TxtSEnquiryNo.ForeColor = Color.LightGray;
              TxtSEnquiryNo.Text = "Press F1 For Choose";
              this.TxtSEnquiryNo.Leave += new System.EventHandler(this.TxtSEnquiryNo_Leave);
              this.TxtSEnquiryNo.Enter += new System.EventHandler(this.TxtSEnquiryNo_Enter);
          }

          private void TxtSCustCode_Leave(object sender, EventArgs e)
          {
              if (TxtSCustCode.Text.Length == 0)
              {
                  TxtSCustCode.Text = "Press F1 For Choose";
                  TxtSCustCode.ForeColor = Color.LightGray;
              }
          }

          private void TxtSCustCode_Enter(object sender, EventArgs e)
          {
              if (TxtSCustCode.Text == "Press F1 For Choose")
              {
                  TxtSCustCode.Text = "";
                  TxtSCustCode.ForeColor = Color.Black;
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

          private void TxtSEnquiryNo_Enter(object sender, EventArgs e)
          {
              if (TxtSEnquiryNo.Text == "Press F1 For Choose")
              {
                  TxtSEnquiryNo.Text = "";
                  TxtSEnquiryNo.ForeColor = Color.Black;
              }
          }

          private void DTP5_ValueChanged(object sender, EventArgs e)
          {
              TxtTo.Text = Convert.ToDateTime(DTP5.Text).ToString("dd/MM/yyyy");
          }

          private void DTP5_Validated(object sender, EventArgs e)
          {
              if (TxtTo.Text != "")
              {
                  if (TxtFrom.Text != "")
                  {
                      if (SW.EntryDtChk("To Date", Convert.ToDateTime(TxtFrom.Text), Convert.ToDateTime(TxtTo.Text), "From Date") == false)
                      {
                          TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                          if (SW.SWValidateDate(Convert.ToDateTime(TxtTo.Text).ToString("MM/dd/yyyy")) == false)
                          {
                              TxtTo.Text = "31/03/" + SW.AccountYear().Substring(5, 4);
                          }
                      }
                  }
              }
          }

          private void DTP4_ValueChanged(object sender, EventArgs e)
          {
              TxtFrom.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy"); 
          }

          private void DTP4_Validated(object sender, EventArgs e)
          {
              if (TxtFrom.Text != "")
              {
                  if (TxtTo.Text != "")
                  {
                      if (SW.EntryDtChkGrt("From Date", Convert.ToDateTime(TxtTo.Text), Convert.ToDateTime(TxtFrom.Text), "To Date") == false)
                      {
                          TxtFrom.Text = "01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4));

                      }
                  }
              }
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
                      MessageBox.Show("Invalid Date");
                      TxtTo.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                  }
              }
          }

          private void TxtFrom_Enter(object sender, EventArgs e)
          {
              SW.CheckDate(TxtFrom, TxtTo);
          }

          private void TxtFrom_KeyPress(object sender, KeyPressEventArgs e)
          {
              SW.CheckDateKeypress(TxtFrom, e);
          }

          private void TxtFrom_Leave(object sender, EventArgs e)
          {
              SW.CheckDate(TxtFrom, TxtTo);
          }

          private void TxtSEnquiryNo_DoubleClick(object sender, EventArgs e)
          {
                  Callsearch("Filter1");
                  SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                  FrmV.ShowDialog(this);
          }

          private void TxtSEnquiryNo_KeyPress(object sender, KeyPressEventArgs e)
          {
                  if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                  {
                      Callsearch("Filter1");
                      SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                      FrmV.ShowDialog(this);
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
                          Callsearch("Filter1");
                          SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                          FrmV.ShowDialog(this);
                      }

                  }
            
              else
              {
                  e.Handled = true;
              }
          }
    


        private void TxtSCustCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Filter2");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            FrmV.ShowDialog(this);   
        }

        private void TxtSCustCode_KeyPress(object sender, KeyPressEventArgs e)
        {
           
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
                {
                    Callsearch("Filter2");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                    FrmV.ShowDialog(this);
                }
              
        }

        private void TxtSCustCode_KeyDown(object sender, KeyEventArgs e)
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                    FrmV.ShowDialog(this);
                }

            }

            else
            {
                e.Handled = true;
            } 
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (tabControl1.SelectedTab.Text == "Edit")
                {
                    if (FlexGrdCustEnquiry.Rows.Count > 1)
                    {
                        DtData1.Rows.Clear();
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        WaterMark();
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustomerCode.Enabled = true;

                        }
                        else
                        {
                            TxtCustomerCode.Enabled = false;
                            
                        }

                        CmbPageSize.SelectedIndex = 0;
                        this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                        Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                        //TxtPageNo.Text = "1";
                        FillGrid("FillGrid1");
                        FlexGrdCustEnquiry.Rows.Count = 2;
                    }
                    else
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            TxtCustomerCode.Enabled = true;
                        }
                        else
                        {
                            TxtCustomerCode.Enabled = false;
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
                     // TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (StrAction == "Cancel")
                    {
                        DtData1.Rows.Clear();
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        FlexGrdCustEnquiry.Rows.Count = 2;
                        //TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        TxtEnquiryNo.Focus();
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {

            StrAction = "Cancel";
            if (SW.SWCallSave(this, StrAction))
            {
                SW.SWCntrlsClear(this);
                FlexGrdCustEnquiry.Rows.Count = 1;
                FlexGrdCustEnquiry.Rows.Count = 1;
                FlxGrdCustItemMap.Rows.Count = 1;
                FlexRisk.Rows.Count = 1;
                FlexDwgExcel.Rows.Count = 1;
                FlexCommonAttach.Rows.Count = 1;
                DtData.Rows.Clear();
                DtData1.Rows.Clear();
                //DtData2.Rows.Clear();
                DtData3.Rows.Clear();
                DtData4.Rows.Clear();
                DtDataCom.Rows.Clear();
                SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                StrAction = "Save";
                BtnSubmit.Text = "&Submit";
                SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                FlexGrdCustEnquiry.Rows.Count = 2;
                FlxGrdCustItemMap.Rows.Count = 2;
                FlexRisk.Rows.Count = 2;
                FlexDwgExcel.Rows.Count = 2;
                BtnSubmit.Enabled = true;
                TxtEnqDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                TxtLocationCode.Focus();
                TxtPreparedby.Text = MdlAuto.StrUserName;
            }
        }

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        }

        private void TxtCustEnqDate_Enter(object sender, EventArgs e)
        {
           
        }

        private void TxtCustEnqDate_Leave(object sender, EventArgs e)
        {
            if (TxtCustEnqDate.Text.Length < 10)
            {
                SW.IsDate(TxtCustEnqDate.Text);
                TxtCustEnqDate.Clear();
                TxtCustEnqDate.Focus();
            }
            else if (TxtCustEnqDate.Text != "")
            {
                if (SW.EntryDtChkGrt("Customer Enquiry Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtCustEnqDate.Text), "Enquiry Date") == false)
                {
                    TxtCustEnqDate.Text = "";
                    TxtCustEnqDate.Focus();
                }
            }
        }

        private void TxtDueDate_Leave(object sender, EventArgs e)
        {
            if (TxtDueDate.Text.Length < 10)
            {
                SW.IsDate(TxtDueDate.Text);
                TxtDueDate.Clear();
                TxtDueDate.Focus();
            }
            else if (TxtDueDate.Text != "")
            {
                if (SW.EntryDtChk("Due Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Enquiry Date") == false)
                {
                    TxtDueDate.Text = "";
                    TxtDueDate.Focus();
                }
            }
        }

        private void dateTimePicker1_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtCustEnqDate.Text != "")
                {
                    if (SW.EntryDtChkGrt("Customer Enquiry Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtCustEnqDate.Text), "Enquiry Date") == false)
                    {
                        TxtCustEnqDate.Text = "";
                       
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void dateTimePicker2_Validated(object sender, EventArgs e)
        {
            try
            {
                if (TxtDueDate.Text != "")
                {
                    if (SW.EntryDtChk("Due Date", Convert.ToDateTime(TxtEnqDate.Text), Convert.ToDateTime(TxtDueDate.Text), "Enquiry Date") == false)
                    {
                        TxtDueDate.Text = "";
                        //TxtDueDate.Focus();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayHeaderTable(String EnqNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectCustEnq("SelectHd",EnqNo, "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    if (Convert.ToString(dt.Rows[0]["EnquiryDate"]) == "")
                    {
                        TxtEnqDate.Text = "";
                    }
                    else
                    {
                        TxtEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["EnquiryDate"]).ToString("dd/MM/yyyy"));
                    }
                    //TxtEnquiryNo.Text = dt.Rows[0]["EnquiryNo"].ToString();
                    TxtCustomerCode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    //TxtCustomerName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                    TxtCustomerName.Text = dt.Rows[0]["CustomerName"].ToString();
                    TxtCustEnqNo.Text = dt.Rows[0]["CustEnquiryNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["CustEnquiryDate"]) == "")
                    {
                        TxtCustEnqDate.Text = "";
                    }
                    else
                    {
                        TxtCustEnqDate.Text = (Convert.ToDateTime(dt.Rows[0]["CustEnquiryDate"]).ToString("dd/MM/yyyy"));
                    }
                    if (Convert.ToString(dt.Rows[0]["DueDate"]) == "")
                    {
                        TxtDueDate.Text = "";
                    }
                    else
                    {
                        TxtDueDate.Text = (Convert.ToDateTime(dt.Rows[0]["DueDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtContactPerson.Text = dt.Rows[0]["ContactPerson"].ToString();
                    CmbEnqType.Text = dt.Rows[0]["EnquiryType"].ToString();
                    TxtDelivery.Text = dt.Rows[0]["Delivery"].ToString();
                    TxtPayTerm.Text = dt.Rows[0]["Payment"].ToString();
                    TxtEnqRemark.Text = dt.Rows[0]["EnqRemark"].ToString();
                    TxtPreparedby.Text = dt.Rows[0]["Preparedby"].ToString();
                    CmbCustomer.Text = dt.Rows[0]["CmbCustomer"].ToString();
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    CboEType.Text = dt.Rows[0]["EType"].ToString();
                    CmpQuotation.Text = dt.Rows[0]["QuationStatus"].ToString();
                    TxtReasion.Text = dt.Rows[0]["RegReasion"].ToString();
                    TxtBussinessVertical.Text = dt.Rows[0]["BusinessVertical"].ToString();
                    CmbType.Text = dt.Rows[0]["OrderType"].ToString();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlexGrdCustEnquiry.Rows.Count = 1;
                dt = BL.SelectCustEnq("SelectDt", EnquiryNo, "", "", "", "", "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexGrdCustEnquiry.Rows.Add();
                        FlexGrdCustEnquiry[i + 1, 1] = dt.Rows[i]["NewPart"].ToString();
                        FlexGrdCustEnquiry[i + 1, 2] = dt.Rows[i]["PartNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                        FlexGrdCustEnquiry[i + 1, 4] = dt.Rows[i]["UOM"].ToString();
                        FlexGrdCustEnquiry[i + 1, 5] = dt.Rows[i]["Quantity"].ToString();
                        FlexGrdCustEnquiry[i + 1, 6] = dt.Rows[i]["Category"].ToString();
                        FlexGrdCustEnquiry[i + 1, 7] = dt.Rows[i]["CategoryType"].ToString();
                        FlexGrdCustEnquiry[i + 1, 9] = dt.Rows[i]["TargetRate"].ToString();
                        FlexGrdCustEnquiry[i + 1, 12] = dt.Rows[i]["Remarks"].ToString();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayTermsTable(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlxGrdCustItemMap.Rows.Count = 1;
                dt = BL.SelectCustEnq("SelectTerms", EnquiryNo, "", "", "", "", "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlxGrdCustItemMap.Rows.Add();
                        FlxGrdCustItemMap[i + 1, 1] = dt.Rows[i]["TermsandCondition"].ToString();
                        
                    }
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayRiskTable(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlexRisk.Rows.Count = 1;
                dt = BL.SelectCustEnq("SelectRisk", EnquiryNo, "", "", "", "", "", "");
                int row = dt.Rows.Count;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexRisk.Rows.Add();
                        FlexRisk[i + 1, 1] = dt.Rows[i]["Risk"].ToString();
                       
                    }
                    SW.SWRowHeaderNocomp(FlexRisk);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayExcelTable(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlexDwgExcel.Rows.Count = 1;
                DtData3 = BL.SelectCustEnq("SelectExcel", EnquiryNo, "", "", "", "", "", "");
                //int row = dt.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i < row; i++)
                //    {
                //        FlexDwgExcel.Rows.Add();
                //        FlexDwgExcel[i + 1, 1] = dt.Rows[i]["DrawingNo"].ToString();

                //    }
            
                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        public void DisplayExcelTableCom(string EnquiryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                FlexCommonAttach.Rows.Count = 1;
                DtDataCom = BL.SelectCustEnq("SelectExcelCom", EnquiryNo, "", "", "", "", "", "");
                //int row = dt.Rows.Count;
                //if (row > 0)
                //{
                //    for (int i = 0; i < row; i++)
                //    {
                //        FlexDwgExcel.Rows.Add();
                //        FlexDwgExcel[i + 1, 1] = dt.Rows[i]["DrawingNo"].ToString();

                //    }

                //}
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FlexEditEnquiry_MouseClick(object sender, MouseEventArgs e)
        {
            int CurrentRow = FlexEditEnquiry.Row;
            if (FlexEditEnquiry.MouseRow > 0)
            {
                if (FlexEditEnquiry.ColSel == 5)
                {
                    SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                    StrAction = "Update";
                    BtnSubmit.Text = "&Update";
                    string sp = (Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    string[] sps;
                    sps = sp.Split("/".ToCharArray());
                    TxtEnquiryNo.Text = Convert.ToString(FlexEditEnquiry[CurrentRow, 1]).Substring(sps[0].Length - 5, 5);
                    DisplayHeaderTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayDtTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayTermsTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayRiskTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayInnerTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayExcelTable(Convert.ToString(FlexEditEnquiry[CurrentRow, 1]));
                    DisplayExcelTableCom(Convert.ToString(FlexEditEnquiry[CurrentRow, 1])); 
                    tabControl1.SelectedTab = TabEnquiry;
                    TxtCustomerCode.Focus();
                    //TxtPreparedby.Text = MdlAuto.StrUserName;
                }
                else if (FlexEditEnquiry.ColSel == 6)
                {
                    SW.SetFunctionalrights("Marketing", "Customer Enquiry");
                    string EnquiryNo = Convert.ToString(FlexEditEnquiry[CurrentRow, 1]);
                    string TblEnquiryNo = SW.SWGet_Name("EnquiryNo", "Tbl_EnquiryHd", "EnquiryNo", EnquiryNo);
                    if (EnquiryNo == TblEnquiryNo)
                    {
                        if (SW.ChkReverseData("This Enquiry No", "Tbl_Feasibility", "CustEnquiryNo", Convert.ToString(FlexEditEnquiry[CurrentRow, 1]), "", "", "Feasibility"))
                        {
                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                CustEnquiry_Activated("", e);
                                String StrDeleteErrorResult;
                                DataTable DeleteDtData = new DataTable();
                                DeleteDtData = BL.SelectCustEnq("Delete", Convert.ToString(FlexEditEnquiry[CurrentRow, 1]), "", "", "", "", "", "");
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
                                    TxtPreparedby.Text = MdlAuto.StrUserName;
                                    if (FlexEditEnquiry.Rows.Count > 1)
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = false;
                                    }
                                    else
                                    {
                                        TxtPageNo.Text = "1";
                                        TxtPageNo.ReadOnly = true;
                                    }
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
                        if (FlexEditEnquiry.Rows.Count > 1)
                        {
                            TxtPageNo.Text = "1";
                            TxtPageNo.ReadOnly = false;
                        }
                        else
                        {
                            TxtPageNo.Text = "1";
                            TxtPageNo.ReadOnly = true;
                        }
                    }
                }
            }
        }

        private void CustEnquiry_Activated(object sender, EventArgs e)
        {
           MdlAuto.StrUpate = "1";
           MdlAuto.StrDelete = "1";
        }

        private void textBox1_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }
        private void FillInnerGridSpec(DataTable DataTab, String st)
        {
            int CurrentRow = FlexGrdCustEnquiry.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData4")
            {
                FlexSpecification.Rows.Count = 1;
                String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;

                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DtData4.Rows[inti]["PartNo"].ToString() == (Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]))) &&
                        (DtData4.Rows[inti]["Category"].ToString() == (Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]))))
                    {
                        FlexSpecification.Rows.Count += 1;
                        FlexSpecification[FlexSpecification.Rows.Count-1, 1] = DataTab.Rows[inti]["Specification"].ToString();
                        FlexSpecification[FlexSpecification.Rows.Count-1, 2] = DataTab.Rows[inti]["EnquirySpecification"].ToString();
                        fill = true;
                        intr += 1;
                    }
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
                if (fill == false)
                {
                    DataTable dt = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0; i < dt.Rows.Count; i++)
                        {
                            FlexSpecification.Rows.Add();
                            FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                            //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                        }

                    }
                    if (FlexSpecification.Rows.Count == 1)
                    {
                        FlexSpecification.Rows.Count = 1;
                        FlexSpecification.Rows.Count = 2;
                    }

                }
            }
            
        }
        private void FlexGrdCustEnquiry_Click(object sender, EventArgs e)
        {
            int CurrentRow = FlexGrdCustEnquiry.RowSel;
            if (FlexGrdCustEnquiry.ColSel == 7)
            {
                String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                DataTable dt = BL.SelectCustEnq("SelectCategoryType", Category, "", "", "", "", "", "");

                if (dt.Rows.Count > 0)
                {
                    CmpType.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        CmpType.Items.Add(dt.Rows[i]["TypeOfCategory"].ToString());
                    }
                   
                }
               
            }
            //if (FlexGrdCustEnquiry.MouseRow > 0)
            //{
                if (FlexGrdCustEnquiry.ColSel == 8)
                {
                   
                    //if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6])))
                    //{

                        TxtPartCode1.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]);
                        TxtCategory.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                        TxtPArtName.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                        PnlSpecification.Visible = true;
                        PnlSpecification.BringToFront();
                        FlexSpecification.Rows.Count = 1;
                      

                        if (StrAction == "Save")
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6])))
                            {

                                String PartNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]);
                                String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);

                                if (DtData4.Rows.Count >= 1)
                                {
                                    FillInnerGridSpec(DtData4, "DtData4");
                                    //if (FlexSpecification.Rows.Count == 1)
                                    //{
                                    //    FlexSpecification.Rows.Count = 1;
                                    //    FlexSpecification.Rows.Count = 2;
                                    //}
                                }
                                else
                                {
                                    DataTable dt = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
                                    if (dt.Rows.Count > 0)
                                    {
                                        for (int i = 0; i < dt.Rows.Count; i++)
                                        {
                                            FlexSpecification.Rows.Add();
                                            FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                                            //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                                        }

                                        SW.SWRowHeaderNocomp(FlexSpecification);
                                    }
                                    //if (FlexSpecification.Rows.Count == 1)
                                    //{
                                    //    FlexSpecification.Rows.Count = 1;
                                    //    FlexSpecification.Rows.Count = 2;
                                    //}
                                }

                            }
                        }
                        else if (StrAction == "Update")
                        {
                            if (DtData4.Rows.Count >= 1)
                            {
                                FillInnerGridSpec(DtData4, "DtData4");
                                //if (FlexSpecification.Rows.Count == 1)
                                //{
                                //    FlexSpecification.Rows.Count = 1;
                                //    FlexSpecification.Rows.Count = 2;
                                //} 
                            }
                            else
                            {
                                String Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);

                                DataTable dt = BL.SelectCustEnq("SelectSpecfication", Category, "", "", "", "", "", "");
                                if (dt.Rows.Count > 0)
                                {
                                    for (int i = 0; i < dt.Rows.Count; i++)
                                    {
                                        FlexSpecification.Rows.Add();
                                        FlexSpecification[i + 1, 1] = dt.Rows[i]["Specification"].ToString();
                                        //FlexSpecification[i + 1, 2] = dt.Rows[i]["TermsId"].ToString();
                                    }

                                    SW.SWRowHeaderNocomp(FlexSpecification);
                                }
                                //if (FlexSpecification.Rows.Count == 1)
                                //{
                                //    FlexSpecification.Rows.Count = 1;
                                //    FlexSpecification.Rows.Count = 2;
                                //}
                            }
                        }

                }
                //}

                if (FlexGrdCustEnquiry.ColSel == 11)
                {

                    //if (!string.IsNullOrEmpty(Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6])))
                    //{

                    TxtInnPartCode.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]);
                    TxtInnEnq.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                    //TxtCategory.Text = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                    PalExcel.Visible = true;
                    FlexDwgExcel.Visible = true;
                    PalExcel.BringToFront();
                    FlexDwgExcel.Rows.Count = 1;
                  
                    if (BtnSubmit.Text == "&Submit")
                    {
                        if (DtData3.Rows.Count >= 1)
                        {
                            FillInnerGrid(DtData3, "DtData3");
                            if (FlexDwgExcel.Rows.Count == 1)
                            {
                                FlexDwgExcel.Rows.Count = 1;
                                FlexDwgExcel.Rows.Count = 2;
                            }
                        }
                        else
                        {
                            if (FlexDwgExcel.Rows.Count == 1)
                            {
                                FlexDwgExcel.Rows.Count = 1;
                                FlexDwgExcel.Rows.Count = 2;
                            }
                        }

                    }
                    else
                    {
                        if (DtData3.Rows.Count >= 1)
                        {

                            FillInnerGrid(DtData3, "DtData3");
                            if (FlexDwgExcel.Rows.Count == 1)
                            {
                                FlexDwgExcel.Rows.Count = 1;
                                FlexDwgExcel.Rows.Count = 2;
                            }
                        }
                        else
                        {
                            String EnquiryNo = TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text;

                            dt = BL.SelectCustEnq("SelectExcel", EnquiryNo, "", "", "", "", "", "");
                            if (dt.Rows.Count > 0)
                            {
                                for (int i = 0; i < dt.Rows.Count; i++)
                                {
                                    FlexDwgExcel.Rows.Add();
                                    FlexDwgExcel[i + 1, 1] = dt.Rows[i]["DrawingNo"].ToString();
                                    FlexDwgExcel[i + 1, 4] = dt.Rows[i]["FielPath"].ToString();
                                }

                                SW.SWRowHeaderNocomp(FlexDwgExcel);
                            }
                            if (FlexDwgExcel.Rows.Count == 1)
                            {
                                FlexDwgExcel.Rows.Count = 1;
                                FlexDwgExcel.Rows.Count = 2;
                            }


                        }
                    //}

                    //}
                }
            }
        }

        private void TxtCustomerName_KeyPress(object sender, KeyPressEventArgs e)
        {
            //try
            //{
            //    if (CmbCustomer.Text == "CUSTOMER")
            //    {
            //        TxtCustomerName.ReadOnly = true;
            //        e.Handled = true;
            //    }
            //    else
            //    {
            //        TxtCustomerName.ReadOnly = false;
            //        e.Handled = false;
            //    }
            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show(ex.Message.ToString());
            //}
        }

        private void TxtCustomerName_KeyDown(object sender, KeyEventArgs e)
        {
            //if (CmbCustomer.Text == "CUSTOMER")
            //{
            //    TxtCustomerName.ReadOnly = true;
            //    e.Handled = true;
            //}
            //else
            //{
            //    TxtCustomerName.ReadOnly = false;
            //    e.Handled = false;
            //}
        }
        //private void CodeGen1()
        //{
        //    if (BtnSubmit.Text == "&Submit")
        //    {
        //        _intIncNo = SW.SWGetMaxCode("Tbl_EnquiryHD", "IncNo", "AccYear", "", SWOT_MFG.MdlAuto.StrAccYear, "");
        //        TxtSchDt.Text = (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy"));
        //        TmpInc = Convert.ToString(String.Format("{0:D3}", _intInc_No));
        //        TxtSchNo.Text = "00" + TmpInc;
        //        TxtSchAcc.Text = Convert.ToString(SW.STGenAccYear().ToString());
        //    }
        //}

        private void ChkCust_CheckedChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (CmbCustomer.Text == "CUSTOMER")
                {
                    TxtCustomerName.BackColor = Color.White;
                    TxtCustomerCode.Clear();
                    TxtCustomerName.Clear();
                    lblhelp2.Visible = false;
                    TxtCustomerName.Enabled = true;
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    FlexGrdCustEnquiry.Rows.Count = 2;
                    TxtCustEnqNo.Clear();
                    TxtDueDate.Clear();
                    TxtContactPerson.Clear();
                    CmbEnqType.SelectedIndex = 0;
                    TxtDelivery.Clear();
                    TxtPreparedby.Clear();
                    TxtPayTerm.Clear();
                    TxtCustomerName.BackColor = Color.White;

                }
                else
                {
                    TxtCustomerName.Enabled = false;
                    TxtCustomerName.BackColor = Color.LightGray;
                }
            }
        }

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlexEditEnquiry.Rows.Count > 1)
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

        private void TxtPreparedby_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    Callsearch("PrePare");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            //    FrmV.Show(this);
            //    e.Handled = true;
            //}
            e.Handled = true;
        }

        private void TxtPreparedby_KeyDown(object sender, KeyEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    Callsearch("PrePare");
            //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            //    FrmV.Show(this);
            //}
        }

        private void TxtPreparedby_Enter(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    lblhelp2s.Visible = true;
            //}
        }

        private void TxtPreparedby_Leave(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
            //    lblhelp2s.Visible = false;
            //} 
        }

        private void TxtPreparedby_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PrePare");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            FrmV.ShowDialog(this);   
        }

        private void TxtEnqRemark_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox2_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.FlexAllowNumeric(textBox1, e);
        }

        private void textBox2_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox2);
        }

        private void textBox1_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox1);
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    LblHelp1.Visible = true;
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
                    TxtLocationCode.ReadOnly = true;
                    LblHelp1.Visible = false;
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
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    TxtLocationCode.ReadOnly = true;
                    if (BtnSubmit.Text == "&Submit")
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                        FrmV.Show(this);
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
                TxtLocationCode.ReadOnly = true;
                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                    FrmV.Show(this);
                    e.Handled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtContactPerson_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("PrePare");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            FrmV.ShowDialog(this);
        }

        private void TxtContactPerson_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp2s.Visible = true;
            }
        }

        private void TxtContactPerson_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PrePare");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                FrmV.Show(this);
            }
        }

        private void TxtContactPerson_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("PrePare");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                FrmV.Show(this);
                e.Handled = true;
            }
        }

        private void TxtContactPerson_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                lblhelp2s.Visible = false;
            }
        }

        private void CmbCustomer_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (CmbCustomer.Text == "NEW")
                {
                    MdlAuto.NewCustomer = "";
                    MdlAuto.NewCustomerName = "";
                    FrmCustomer Customer = new FrmCustomer();
                    Customer.WindowState = FormWindowState.Normal;
                    Customer.StartPosition = FormStartPosition.CenterParent;
                    Customer.Show();
                    Customer.BringToFront();

                   
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtCustEnqDate_KeyPress(object sender, KeyPressEventArgs e)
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
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtDueDate_KeyPress(object sender, KeyPressEventArgs e)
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
                        SW.SWDate(keyascii, TxtDueDate);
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

        private void FlexGrdCustEnquiry_DoubleClick(object sender, EventArgs e)
        {
            if ((FlexGrdCustEnquiry.MouseCol > 0) && (FlexGrdCustEnquiry.MouseRow > 0))
            {
                if (FlexGrdCustEnquiry.ColSel == 2)
                {
                        int CurRow = FlexGrdCustEnquiry.RowSel;                  
                        if ((Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "") || (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) != "True"))
                        {                            
                            Callsearch("Part");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                            FrmV.ShowDialog(this);
                        }
                    }
                }
                if (FlexGrdCustEnquiry.ColSel == 4)
                {
                        int CurRow = FlexGrdCustEnquiry.RowSel; 
                        if (Convert.ToString(FlexGrdCustEnquiry[CurRow, 1]) == "True")
                        {
                            Callsearch("UOMMaster");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                            FrmV.ShowDialog(this);
                        }
                   
                }
                if (FlexGrdCustEnquiry.ColSel == 6)
                {

                        Callsearch("Category");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
                        FrmV.ShowDialog(this);
                    

                }
            }

        private void FlexGrdCustEnquiry_EnterCell(object sender, EventArgs e)
        {
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                String Chk = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                if ((FlexGrdCustEnquiry.ColSel == 2))
                {
                    if ((Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]) == "") || (Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]) != "True"))
                    {
                        label17.Visible = true;
                        label18.Visible = true;
                        label19.Visible = true;

                        FlexGrdCustEnquiry.Cols[2].AllowEditing = false;
                        FlexGrdCustEnquiry.Cols[3].AllowEditing = false;
                        //FlexGrdCustEnquiry.Cols[4].AllowEditing = true;
                    }
                    else
                    {
                        label17.Visible = true;
                        label18.Visible = true;
                        label19.Visible = false;
                        FlexGrdCustEnquiry.Cols[2].AllowEditing = true;
                        FlexGrdCustEnquiry.Cols[3].AllowEditing = true;
                        //FlexGrdCustEnquiry.Cols[4].AllowEditing = false;
                    }
                }
            }
        }

        private void FlexGrdCustEnquiry_CellChecked(object sender, RowColEventArgs e)
        {
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                int selectedRow = FlexGrdCustEnquiry.RowSel;
                String Chk = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                if ((FlexGrdCustEnquiry.ColSel == 1))
                {
                    if ((Chk == "False") || (Chk == ""))
                    {
                        label17.Visible = true;
                        label18.Visible = true;
                        label19.Visible = true;


                        //if ((FlexGrdCustEnquiry.Rows.Count - FlexGrdCustEnquiry.Rows.Fixed) > 1)
                        //{
                        //        FlexGrdCustEnquiry.Rows.Remove(FlexGrdCustEnquiry.RowSel);
                        //}
                        //else if ((FlexGrdCustEnquiry.Rows.Count - FlexGrdCustEnquiry.Rows.Fixed) == 1)
                        //{
                        //    FlexGrdCustEnquiry.Rows.Count = FlexGrdCustEnquiry.Rows.Fixed;
                        //    FlexGrdCustEnquiry.Rows.Count = 2;
                        //}


                        //FlexGrdCustEnquiry.selectedRow.count = 1;
                        FlexGrdCustEnquiry.Cols[2].AllowEditing = false;
                        FlexGrdCustEnquiry.Cols[3].AllowEditing = false;
                        //FlexGrdCustEnquiry.Cols[4].AllowEditing = true;
                    }
                    else
                    {
                        label17.Visible = true;
                        label18.Visible = true;
                        label19.Visible = false;
                        /*
                        if (Convert.ToString(FlexGrdCustEnquiry[FlexGrdCustEnquiry.RowSel, 2]) != "")
                        {
                            if ((FlexGrdCustEnquiry.Rows.Count - FlexGrdCustEnquiry.Rows.Fixed) > 1)
                            {

                                FlexGrdCustEnquiry.Rows.Remove(FlexGrdCustEnquiry.RowSel);
                                FlexGrdCustEnquiry[FlexGrdCustEnquiry.RowSel, 1] = true;
                            }
                            else if ((FlexGrdCustEnquiry.Rows.Count - FlexGrdCustEnquiry.Rows.Fixed) == 1)
                            {

                                FlexGrdCustEnquiry.Rows.Count = FlexGrdCustEnquiry.Rows.Fixed;
                                FlexGrdCustEnquiry.Rows.Count = 2;
                                FlexGrdCustEnquiry[FlexGrdCustEnquiry.RowSel, 1] = true;
                            }
                        }*/
                        //FlexGrdCustEnquiry.Rows.Count = 1;
                        //FlexGrdCustEnquiry.Rows.Count = 2;
                        FlexGrdCustEnquiry.Cols[2].AllowEditing = true;
                        FlexGrdCustEnquiry.Cols[3].AllowEditing = true;
                        //FlexGrdCustEnquiry[selectedRow, 1] = true;
                        //FlexGrdCustEnquiry.Cols[4].AllowEditing = false;
                    }
                }
            }
        }

        private void FlexEditEnquiry_AfterSort(object sender, SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(FlexEditEnquiry);
            FlexEditEnquiry.Select(1, 1);
        }
        private void FillInnerGrid(DataTable DataTab, String st)
        {
            int selectedRow = FlexDwgExcel.Row;
            //if (!string.IsNullOrEmpty(Convert.ToString(GrdflxSCPO[selectedRow, 1])))
            //{
            int CurrentRow = FlexGrdCustEnquiry.Row;
            String str = null;
            str = DataTab.ToString();
            if (st == "DtData3")
            {
                FlexDwgExcel.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["PartNo"].ToString() == (Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]))))
                    {
                        FlexDwgExcel.Rows.Count += 1;
                        FlexDwgExcel[FlexDwgExcel.Rows.Count-1, 1] = DataTab.Rows[inti]["DrawingNo"].ToString();
                        FlexDwgExcel[FlexDwgExcel.Rows.Count-1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                        fill = true;
                        intr += 1;
                    }
                    //else 
                    //{
                    //    if (BtnSubmit.Text == "&Submit")
                    //    {
                    //        if (fill == false)
                    //        {
                    //            if (FlexDwgExcel.Rows.Count == 1)
                    //            {
                    //                FlexDwgExcel.Rows.Count = 1;
                    //                FlexDwgExcel.Rows.Count = 2;
                    //            }
                    //        }
                    //    }
                    //}
                }
            }
            // }
        }
        private void FillInnerGridCom1(DataTable DataTab, String st)
        {

            String str = null;
            str = DataTab.ToString();
            if (st == "DtDataCom")
            {
                FlexCommonAttach.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    //if ((DataTab.Rows[inti]["EnquiryNo"].ToString() == TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text))
                    //{
                        FlexCommonAttach.Rows.Count += 1;
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 1] = DataTab.Rows[inti]["DrawingNo"].ToString();
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                        fill = true;
                        intr += 1;
                    //}

                }
            }

        }
        private void FillInnerGridCom(DataTable DataTab, String st)
        {
       
            String str = null;
            str = DataTab.ToString();
            if (st == "DtDataCom")
            {
                FlexCommonAttach.Rows.Count = 1;
                int inti = 0;
                int intj = 0;
                intj = DataTab.Rows.Count;
                int intr = 0;
                intr = 0;
                bool fill = false;
                for (inti = 0; inti <= intj - 1; inti++)
                {
                    if ((DataTab.Rows[inti]["EnquiryNo"].ToString() == TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text))
                    {
                        FlexCommonAttach.Rows.Count += 1;
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 1] = DataTab.Rows[inti]["DrawingNo"].ToString();
                        FlexCommonAttach[FlexCommonAttach.Rows.Count - 1, 4] = DataTab.Rows[inti]["FielPath"].ToString();
                        fill = true;
                        intr += 1;
                    }
                    
                }
            }
           
        }
        private void btnatch_Click(object sender, EventArgs e)
        {
            PanelCommonAttch.Visible = true;
            PanelCommonAttch.BringToFront();
            FlexCommonAttach.BringToFront();
            FlexCommonAttach.Rows.Count = 1;
            TxtinnCust.Text = TxtinnCust.Text;
                TxtInneCustName.Text = TxtCustomerName.Text;
            ////if(bt
            //if (FlexCommonAttach.Rows.Count == 1)
            //{
            //    FlexCommonAttach.Rows.Count = 1;
            //    FlexCommonAttach.Rows.Count = 2;
            //}
            if (DtDataCom.Rows.Count >= 1)
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    FillInnerGridCom1(DtDataCom, "DtDataCom");
                }
                else
                {
                    FillInnerGridCom(DtDataCom, "DtDataCom");
                }
                if (FlexCommonAttach.Rows.Count == 1)
                {

                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }
            else
            {
                if (FlexCommonAttach.Rows.Count == 1)
                {
                    FlexCommonAttach.Rows.Count = 1;
                    FlexCommonAttach.Rows.Count = 2;
                }
            }

            
        }
        private void InnerDataDelEcxel(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlexGrdCustEnquiry.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string DCNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                        //string PlanNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                        string Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                        string PartCode = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]);

                        if ((DtData3.Rows[j - 1]["PartNo"].ToString() == PartCode))
                        {
                            DtData3.Rows.Remove(DtData3.Rows[j - 1]);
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
        private void InnerDataDelEcxelCom(DataTable DT2)
        {
            try
            {
               
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        if ((DtDataCom.Rows[j - 1]["EnquiryNo"].ToString() == TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text))

                        {
                            DtDataCom.Rows.Remove(DtDataCom.Rows[j - 1]);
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
                            string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry";

                            string sourceFile = System.IO.Path.Combine(sourcePath);
                            UplodeFile = System.IO.Path.Combine(sourcePath);
                            string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                            if (!System.IO.Directory.Exists(targetPath))
                            {
                                System.IO.Directory.CreateDirectory(targetPath);
                            }
                            UplodeFile = destFile;

                            string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry\\" + fileName + "." + sps.Last();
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
                        string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry";

                        string sourceFile = System.IO.Path.Combine(sourcePath);
                        UplodeFile = System.IO.Path.Combine(sourcePath);
                        string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                        if (!System.IO.Directory.Exists(targetPath))
                        {
                            System.IO.Directory.CreateDirectory(targetPath);
                        }
                        UplodeFile = destFile;

                        string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "Attached Documents\\CustomerEnquiry\\" + fileName + "." + sps.Last();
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



        private void btnok_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexDwgExcel.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexDwgExcel[i, 4]);
                String Drawingno = Convert.ToString(FlexDwgExcel[i, 1]);
                string item = TxtInnPartCode.Text + "-" + Drawingno + "-" + i;
                FileCopy(Path, item);
                FlexDwgExcel[i, 4] = Convert.ToString(UplodeFile);
            }
            InnerDataDelEcxel(DtData3);
            for (int j = 1; j < FlexDwgExcel.Rows.Count; j++)
            {
                DRow3 = DtData3.NewRow();
                DRow3["EnquiryNo"] = TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text;
                DRow3["FielPath"] = Convert.ToString(FlexDwgExcel[j, 4]);
                DRow3["PartNo"] = TxtInnPartCode.Text;
                DRow3["PartName"] = TxtInnEnq.Text;
                DRow3["DrawingNo"] = Convert.ToString(FlexDwgExcel[j, 1]);
                DRow3["SINO"] = Convert.ToInt32(j);
                DtData3.Rows.Add(DRow3);
                DtAllocate3 = DtData3;
            }
            //if (DtData3.Rows.Count > 0)
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = DtData3.Rows.Count + " Attachment Available";
            //    LblAttachment.ForeColor = Color.Green;
            //}
            //else
            //{
            //    LblAttachment.Visible = true;
            //    LblAttachment.Text = "Attachment Not Available";
            //    LblAttachment.ForeColor = Color.Red;
            //}
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PalExcel.Visible = false;
            PalExcel.SendToBack();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            PalExcel.Visible = false;
            PalExcel.SendToBack();
            FlexDwgExcel.Rows.Count = 1;
        }

        private void FlexDwgExcel_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexDwgExcel.Row;
            if (FlexDwgExcel.ColSel == 2)
            {
                if (Convert.ToString(TxtInnPartCode.Text) != "")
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
                if (Convert.ToString(TxtInnPartCode.Text) != "")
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

        private void FlexRisk_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexRisk.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexRisk);
                    SW.SWRowHeaderNocomp(FlexRisk);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexRisk.RowSel;
                int Col = FlexRisk.ColSel;

                FlexRisk.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexRisk);
                SW.SWRowHeaderNocomp(FlexRisk);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexRisk, FlexRisk.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexRisk);
        }

        private void FlxGrdCustItemMap_KeyDown(object sender, KeyEventArgs e)
        {
           // int keyCode = (int)Keys.F1;
            //if (e.KeyCode == Keys.Enter)
            //{
            //    e.SuppressKeyPress = true;
            //}
            //if ((int)e.KeyCode == keyCode)
            //{
            //    if (FlxGrdCustItemMap.ColSel == 1)
            //    {
            //        Callsearch("Terms");
            //        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            //        FrmV.ShowDialog(this);
            //    }
            //}
            if (e.KeyCode == Keys.F2)
            {
                if (FlxGrdCustItemMap.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlxGrdCustItemMap);
                    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlxGrdCustItemMap.RowSel;
                int Col = FlxGrdCustItemMap.ColSel;

                FlxGrdCustItemMap.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlxGrdCustItemMap);
                SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlxGrdCustItemMap, FlxGrdCustItemMap.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
        }

        private void FlexDwgExcel_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexDwgExcel.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexDwgExcel);
                    SW.SWRowHeaderNocomp(FlexDwgExcel);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexDwgExcel.RowSel;
                int Col = FlexDwgExcel.ColSel;

                FlexDwgExcel.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexDwgExcel);
                SW.SWRowHeaderNocomp(FlexDwgExcel);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexDwgExcel, FlexDwgExcel.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexDwgExcel);
        }
        public void DisplayInnerTable(string EnquiryNo)
        {

            DtData4 = BL.SelectCustEnq("SelectEditSpec", EnquiryNo, "", "", "", "", "", "");
        }
        private void InnerDataDel1(DataTable DT2)
        {
            try
            {
                int CurrentRow = FlexGrdCustEnquiry.RowSel;
                //string InvNo = Convert.ToString(TxtInvNo.Text);
                int j = 0;
                j = DT2.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                        //string DCNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]);
                        //string PlanNo = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 3]);
                        string Category = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 6]);
                        string PartCode = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]);

                        if ((DtData4.Rows[j - 1]["PartNo"].ToString() == PartCode & DtData4.Rows[j - 1]["Category"].ToString() ==Category ))
                        {
                            DtData4.Rows.Remove(DtData4.Rows[j - 1]);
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
            InnerDataDel1(DtData4);
            for (int j = 1; j < FlexSpecification.Rows.Count; j++)
            {
                if (Convert.ToString(FlexSpecification[j, 2]) != "")
                {
                    DRow4 = DtData4.NewRow();
                    DRow4["EnquiryNo"] = TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text;
                    DRow4["PartNo"] = TxtPartCode1.Text;
                    DRow4["PartName"] = TxtPArtName.Text;
                    DRow4["Category"] = TxtCategory.Text;
                    DRow4["Specification"] = Convert.ToString(FlexSpecification[j, 1]);
                    DRow4["EnquirySpecification"] = Convert.ToString(FlexSpecification[j, 2]);
                    DRow4["SINO"] = Convert.ToInt32(j);
                    DtData4.Rows.Add(DRow4);
                    DtAllocate4 = DtData4;
                }
            }
            PnlSpecification.Visible = false;
            PnlSpecification.SendToBack();
        }

        private void BtnCancelSpec_Click(object sender, EventArgs e)
        {
            PnlSpecification.Visible = false;
            FlexSpecification.Rows.Count = 1;
            PnlSpecification.SendToBack();
        }

        private void FlexSpecification_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexSpecification.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexSpecification);
                    SW.SWRowHeaderNocomp(FlexSpecification);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexSpecification.RowSel;
                int Col = FlexSpecification.ColSel;

                FlexSpecification.Clear(ClearFlags.Content, Row, Col);

            }
            //}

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
            SW.SWRowHeaderNocomp(FlexSpecification);
        }

        private void FlexDwgExcel_Enter(object sender, EventArgs e)
        {
            label46.Visible = true;
            label47.Visible = true;
        }

        private void FlexDwgExcel_Leave(object sender, EventArgs e)
        {
            label46.Visible = false;
            label47.Visible = false;
        }

        private void FlexSpecification_Enter(object sender, EventArgs e)
        {
            label42.Visible = true;
            label43.Visible = true;
        }

        private void FlexSpecification_Leave(object sender, EventArgs e)
        {
            label42.Visible = false;
                label43.Visible=false;
        }

        private void CmpQuotation_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmpQuotation.Text == "Regretted")
            {
                label44.Visible = true;
                TxtReasion.Visible = true;
            }
            else
            {
                label44.Visible = false;
                TxtReasion.Visible = false;
            }
        }

        private void TxtCustEnqNo_Enter(object sender, EventArgs e)
        {
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void FlxGrdCustItemMap_DoubleClick(object sender, EventArgs e)
        {
            //Callsearch("Terms");
            //SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
            //FrmV.ShowDialog(this);
        }

        private void FlxGrdCustItemMap_KeyPress(object sender, KeyPressEventArgs e)
        {
        //    Callsearch("Terms");
        //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "Enquiry");
        //    FrmV.ShowDialog(this);
        }

        private void button3_Click(object sender, EventArgs e)
        {
            for (int i = 1; i < FlexCommonAttach.Rows.Count; i++)
            {
                String Path = Convert.ToString(FlexCommonAttach[i, 4]);
                String Drawingno = Convert.ToString(FlexCommonAttach[i, 1]);
                string item =TxtCustomerCode.Text + "-" + TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text + "-" + Drawingno +"-"+TxtCustEnqNo.Text+ "-" + i;
                FileCopy(Path, item);
                FlexCommonAttach[i, 4] = Convert.ToString(UplodeFile);
            }
            InnerDataDelEcxelCom(DtDataCom);
            for (int j = 1; j < FlexCommonAttach.Rows.Count; j++)
            {
                DRowCom = DtDataCom.NewRow();
                DRowCom["EnquiryNo"] = TxtLocationCode.Text + TxtEnquiryNo.Text + '/' + TxtAccYear.Text;
                DRowCom["FielPath"] = Convert.ToString(FlexCommonAttach[j, 4]);
                DRowCom["DrawingNo"] = Convert.ToString(FlexCommonAttach[j, 1]);
                DRowCom["SINO"] = Convert.ToInt32(j);
                DtDataCom.Rows.Add(DRowCom);
                DtAllocateCom = DtDataCom;
            }
            if (DtDataCom.Rows.Count > 0)
            {
                LblAttachment.Visible = true;
                LblAttachment.Text = DtDataCom.Rows.Count + " Attachment Available";
                LblAttachment.ForeColor = Color.Green;
            }
            else
            {
                LblAttachment.Visible = true;
                LblAttachment.Text = "Attachment Not Available";
                LblAttachment.ForeColor = Color.Red;
            }
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
        }

        private void BtnComm_Click(object sender, EventArgs e)
        {

            PanelCommonAttch.Visible = false;
            PanelCommonAttch.SendToBack();
            FlexCommonAttach.Rows.Count = 1;
        }

        private void FlexCommonAttach_Click(object sender, EventArgs e)
        {
            int selectedRow = FlexCommonAttach.Row;
            if (FlexCommonAttach.ColSel == 2)
            {

                DialogResult result = openFileDialog2.ShowDialog();
                if (result == DialogResult.OK)
                {
                    string file = openFileDialog2.FileName;
                    String filename = DialogResult.ToString();
                    FlexCommonAttach[selectedRow, 4] = file;
                    FileExtension = Path.GetExtension(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                }
            }
            if (FlexCommonAttach.ColSel == 3)
            {
                if (Convert.ToString(FlexCommonAttach[selectedRow, 4]) != "")
                {
                    DataSet DS = new DataSet();
                    DS = BL.Salessettingscreen("Selecthd", "");
                    int row = DS.Tables[0].Rows.Count;
                    if (row > 0)
                    {
                        if (Convert.ToString(DS.Tables[0].Rows[0]["AttchDoc"]) == "1")
                        {
                            string PAth = Convert.ToString(FlexCommonAttach[selectedRow, 4]);
                            string targetURL = "http:" + PAth;
                            System.Diagnostics.Process.Start(targetURL);
                        }
                        else
                        {
                            System.Diagnostics.Process.Start(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                        }
                    }
                    else
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(FlexCommonAttach[selectedRow, 4]));
                    }
                }
                
            }

        }

        private void FlexCommonAttach_Enter(object sender, EventArgs e)
        {
            label48.Visible = true;
            label49.Visible = true;
        }

        private void FlexCommonAttach_Leave(object sender, EventArgs e)
        {
            label48.Visible = false;
            label49.Visible = false;
        }

        private void FlexCommonAttach_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if (e.KeyCode == Keys.F2)
            {
                if (FlexCommonAttach.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexCommonAttach);
                    SW.SWRowHeaderNocomp(FlexCommonAttach);
                }
            }
            //if (FlexGrdCustEnquiry.ColSel == 14)
            //{
            if (e.KeyCode == Keys.Delete)
            {
                int Row = FlexCommonAttach.RowSel;
                int Col = FlexCommonAttach.ColSel;

                FlexCommonAttach.Clear(ClearFlags.Content, Row, Col);

            }
            //}

            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexCommonAttach);
                SW.SWRowHeaderNocomp(FlexCommonAttach);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexCommonAttach, FlexCommonAttach.Cols.Count, 13);
            }
            SW.SWRowHeaderNocomp(FlexCommonAttach);
        }

        private void FlexGrdCustEnquiry_LeaveEdit(object sender, RowColEventArgs e)
        {

        }

        private void FlexGrdCustEnquiry_LeaveCell(object sender, EventArgs e)
        {
            //int CurrentRow = FlexGrdCustEnquiry.RowSel;
            //if(FlexGrdCustEnquiry.Rows.Count>0)
            //{
            //    if (FlexGrdCustEnquiry.ColSel == 2)
            //    {
            //        String Partno = Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]);

            //        string a, b;
            //        int currow = FlexGrdCustEnquiry.RowSel;

            //        b = Convert.ToString(FlexGrdCustEnquiry[currow, 2]);
            //        for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 2; i++)
            //        {
            //            a = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);
            //            if (a == b)
            //            {

            //                MessageBox.Show("This Data is Already Exist", SW.strCompanyName);
            //                FlexGrdCustEnquiry[currow, 2] = "";
            //            }


            //        }
            //        //int i = 0;
            //        //int j = 0;
            //        //j = FlexGrdCustEnquiry.Rows.Count;
            //        //if (j > 1)
            //        //{
            //        //    for (i = 0; i <= j - 1; i++)
            //        //    {
            //        //        if (Partno == Convert.ToString(FlexGrdCustEnquiry[i, 2]))
            //        //        {
            //        //            MessageBox.Show("This Data Already Exist", SW.strCompanyName);
            //        //            return;

            //        //        }
            //        //    }
            //        //}
            //    }
            //    SW.SWRowHeaderNocomp(FlxGrdCustItemMap);
            //}
        }

        private void PanelCommonAttch_Paint(object sender, PaintEventArgs e)
        {

        }
        
       

        
        
    }
}
