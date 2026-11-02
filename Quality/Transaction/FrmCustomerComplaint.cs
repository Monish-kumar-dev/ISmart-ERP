using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using C1.Win.C1FlexGrid;
using System.Net;
using System.Net.Mail;
using System.Data.SqlClient;
using System.IO;

namespace SWOT_MFG
{
    public partial class FrmCustomerComplaint : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult, TmpInc;
        DataTable dt = new DataTable();
        DataTable DtData7 = new DataTable();
        DataTable DtAllocate7 = new DataTable();
        DataTable DS = new DataTable();
        DataRow DRow7;
        String str;
        DataTable DtData8 = new DataTable();
        DataTable DtAllocate8 = new DataTable();
        String Data = "0";
        DataRow DRow8;
        String UplodeFile = "";
        string FileExtension = "";
        String FilePath = "";
        int _intIncNo, _RevIncNo;
        String TmprevInc;
        String LState = "", VState = "";
      
        private static string CostEstimationNo, RefWoNo = "";
        string PreparedByEmail, Approveditem, ApprovedByEmail = "";
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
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
        public FrmCustomerComplaint(string EntryNo = "")
        {
          
         
            InitializeComponent();
          
            BtnCancel.Visible = true;
            //CmbOrderType.Enabled = true;
           label17.Visible=true;
            CmbStatus.Visible=true;
           label44.Visible=true;
           TxtApprovedBy.Visible=true;
           LblReason.Visible = true;
            TxtReason.Visible=true;
            BtnApprovalUpload.Visible = true;


        
                DtData8.Columns.Add(new DataColumn("InnAppEntryNo", typeof(String)));
                DtData8.Columns.Add(new DataColumn("InnAppEntryDate", typeof(String)));
                DtData8.Columns.Add(new DataColumn("InnAppCustomerCode", typeof(String)));
                DtData8.Columns.Add(new DataColumn("InnAppCustomerName", typeof(String)));
                DtData8.Columns.Add(new DataColumn("InnAppWoNo", typeof(String)));
                DtData8.Columns.Add(new DataColumn("InnAppWODate", typeof(String)));
                DtData8.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData8.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData8.Columns.Add(new DataColumn("DocUpload", typeof(String)));
          
           
            //lblAppHelp.Visible = false;
            if (!String.IsNullOrEmpty(EntryNo))
            {
                //groupBox3.Enabled = false;
                //groupBox2.Enabled = true;
                //CmbOrderType.Enabled = false;
                string sp = (Convert.ToString(EntryNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                //  txtWoNo.Text = Convert.ToString(WoNo).Substring(sps[0].Length - 6, 6);
                string g = SW.SWGet_Name("EntryDate", "Tbl_CustComplaintHd", "EntryNo", EntryNo);
                if (Convert.ToDateTime(g) < Convert.ToDateTime("2017-11-20"))
                {
                    TxtEntryNo.Text = Convert.ToString(EntryNo).Substring(sps[0].Length - 5, 5);
                }
                else
                {
                    TxtEntryNo.Text = Convert.ToString(EntryNo).Substring(sps[0].Length - 6, 6);
                }
                DisplayHeaderTable(EntryNo);
                DisplayDtTable(EntryNo);
                DisplayDtTable1(EntryNo);
                //DisplayDtTable2(EntryNo);

                BtnSubmit.Text = "&Update";
                StrAction = "Update";
              
                CmbStatus.Visible = true;
                label44.Visible = true;
                TxtApprovedBy.Visible = true;
                string EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_LoginDetails", "UserName", MdlAuto.StrUserName);
                string EmployeeName = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", EmployeeCode);
                TxtApprovedBy.Text = EmployeeName;
                //lblAppHelp.Visible = true;
                if (BtnSubmit.Text == "&Update")
                {
                    if (CmbStatus.Text == "Closed")
                    {
                        CmbStatus.BackColor = Color.Green;
                        CmbStatus.SelectedItem = false;
                    }
                    else if (CmbStatus.Text == "Open")
                    {
                        CmbStatus.BackColor = Color.OrangeRed;
                    }
                  
                }
                Data = "1";
            }
            label36.Visible = true;
            TxtPOValidtill.Visible = true;
           
          
        }
        protected void CodeGen()
        {
            if (CmbOrderType.Text != "Sample")
            {
                //_intIncNo = SW.SWGetMaxCode("Tbl_CustPo1Hd", "IncNo", "LocationCode", "AccYear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                _intIncNo = SW.SWGetMaxCodeThree("Tbl_CustComplaintHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "TypeofMode", cmbType.Text);
            }
            else
            {
                _intIncNo = SW.SWGetMaxCodeThree("Tbl_CustComplaintHd", "IncNo", "LocationCode", TxtLocationCode.Text, "AccYear", SWOT_MFG.MdlAuto.StrAccYear, "POType", CmbOrderType.Text);
            }
            TmpInc = Convert.ToString(string.Format("{0:D5}", _intIncNo));
            txtAccYear.Text = Convert.ToString(SW.STGenAccYear().ToString());
            if (CmbOrderType.Text != "Sample")
            {
                if (cmbType.Text == "Export")
                {
                    TxtEntryNo.Text = "E" + TmpInc + "/" + txtAccYear.Text;
                }
                else
                {
                    TxtEntryNo.Text = "D" + TmpInc + "/" + txtAccYear.Text;
                }
            }
            else
            {
                TxtEntryNo.Text = "S" + TmpInc + "/" + txtAccYear.Text;
            }
            TxtEntryDate.Text = Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy");
         TxtIncMat.Text = TmpInc;
        }

        private void digit()
        {
            if (TxtSubTotal.Text == "") TxtSubTotal.Text = "0.00";
            if (TxtInvoiceValue.Text == "") TxtInvoiceValue.Text = "0.00";
            if (TxtLotSize.Text == "") TxtLotSize.Text = "0.00";
            
        }

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 4]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 4] = "0.000";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 5]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 5] = "0.00";
                }
                if (Convert.ToString(FlexGrdCustEnquiry[i + 1, 6]) == "")
                {
                    FlexGrdCustEnquiry[i + 1, 6] = "0.00";
                }
               
            }
        }

        private void CalTotal()
        {
            try
            {
                digit();
                Stringcheck();
                Double _Qty, _Rate, _Amount = 0.00, S1=0.00;

                for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
                {
                    _Qty = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                    _Rate = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 5]);
                    _Amount = Convert.ToDouble(_Qty * _Rate);
                    FlexGrdCustEnquiry[i + 1, 6] = Convert.ToDouble((_Amount)).ToString("0.00"); ;
                    S1 += Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]);
                  
                }
                TxtSubTotal.Text = Convert.ToString(S1);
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
                int CurrentRow = FlexGrdCustEnquiry.Row;
                switch (_strOpt)
                {
                    case "Location":
                        SW.SWComSearch("MarketingCallsearch2", "LOCATION", "Location", "", "", "", "", "", "", "", "", "");
                        break;
                    case "WoNo":
                        SW.SWComSearch("MarketingCallsearch2", "WoNo", "WoNo", TxtInvoiceNo.Text, "", "", "", "", "", "", "", "");
                        break;
                    case "Part":
                        //SW.SWComSearch("MarketingCallsearch2", "Part", "Part", TxtCustcode.Text, "", "", "", "", "", "", "", "");
                        //SW.SWComSearch("MarketingCallsearch2", "Part", "Part", TxtInvoiceNo.Text,txtWoNo.Text,"", "", "", "", "", "", "", 1);
                        SW.SWComSearch("MarketingCallsearch2", "Part", "Part", TxtInvoiceNo.Text, txtWoNo.Text, "", "", "", "", "", "", "");
                        break;
                    case "EditEntryNo":
                        SW.SWComSearch("MarketingCallsearch2", "EditEntryNo", "EditEntryNo", TxtSCustomerCode.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                        break;
                    case "EditCustomerCode":
                        SW.SWComSearch("MarketingCallsearch2", "EditCustomerCode", "EditCustomerCode", TxtSWoNo.Text, TxtFrom.Text, TxtTo.Text, "", "", "", "", "", "");
                        break;
                    case "InvoiceNo":
                        SW.SWComSearch("MarketingCallsearch2", "InvoiceNo", "InvoiceNo", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text, "", "", "", "", "", "", "");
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
                  
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        break;
                    case "InvoiceNo":
                        TxtInvoiceNo.Text = FrmViewNew.listvar;
                        TxtInvoiceDate.Text = FrmViewNew.ListSubVar;
                        txtWoNo.Clear();
                        TxtCustcode.Clear();
                        TxtCustName.Clear();
                        TxtQuotNo.Clear();
                        TxtQuotDate.Clear();
                        txtCustOrdNo.Clear();
                        TxtCustOrderDt.Clear();
                        CmbContractType.SelectedIndex = -1;
                        CmbSalesType.SelectedIndex = -1;
                        TxtReceivedFrom.Clear();
                            TxtReceivedByName.Clear();
                            CmbOrderType.SelectedIndex = -1;
                                cmbType.SelectedIndex = -1;
                                CmbBussiness.SelectedIndex = -1;
                                    TxtPOValidtill.Clear();
                                    TxtLotSize.Clear();
                                    TxtInvoiceValue.Clear();
                        break;
                    case "WoNo":
                        txtWoNo.Text = FrmViewNew.listvar;
                        TxtWoDt.Text = FrmViewNew.ListSubVar;
                        TxtCustcode.Text = FrmViewNew.ListSubVar1;
                        TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", TxtCustcode.Text);
                        TxtQuotNo.Text = FrmViewNew.ListSubVar5;
                        if (SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", TxtQuotNo.Text) != "")
                        {
                            TxtQuotDate.Text = Convert.ToDateTime(SW.SWGet_Name("QuotationDate", "Tbl_QuotationHd", "QuotationNo", TxtQuotNo.Text)).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtQuotDate.Text = "";
                        }
                        txtCustOrdNo.Text = FrmViewNew.ListSubVar4;
                        if (SW.SWGet_Name("CustPoDate", "ViwWoAmd", "WoNo", txtWoNo.Text) != "")
                        {
                            TxtCustOrderDt.Text = Convert.ToDateTime(SW.SWGet_Name("CustPoDate", "ViwWoAmd", "WoNo", txtWoNo.Text)).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtCustOrderDt.Text = "";
                        }
                        CmbContractType.Text = SW.SWGet_Name("ContractType", "ViwWoAmd", "WoNo", txtWoNo.Text);
                        CmbSalesType.Text = SW.SWGet_Name("SalesType", "ViwWoAmd", "WoNo", txtWoNo.Text);
                        TxtReceivedFrom.Text = SW.SWGet_Name("ReceivedFrom", "ViwWoAmd", "WoNo", txtWoNo.Text);
                        TxtReceivedByName.Text = SW.SWGet_Name("ReceivedBy", "ViwWoAmd", "WoNo", txtWoNo.Text);
                        CmbOrderType.Text = SW.SWGet_Name("PoType", "ViwWoAmd", "WoNo", txtWoNo.Text);
                        cmbType.Text = FrmViewNew.ListSubVar2;
                        CmbBussiness.Text = SW.SWGet_Name("BussinessVertical", "ViwWoAmd", "WoNo", txtWoNo.Text);
                        if (SW.SWGet_Name("PoValidTill", "Tbl_CustPo1Hd", "WoNo", txtWoNo.Text) != "")
                        {
                            TxtPOValidtill.Text = Convert.ToDateTime(SW.SWGet_Name("PoValidTill", "Tbl_CustPo1Hd", "WoNo", txtWoNo.Text)).ToString("dd/MM/yyyy");
                        }
                        else
                        {
                            TxtPOValidtill.Text = "";
                        }
                        TxtLotSize.Text = FrmViewNew.ListSubVar3;
                        TxtInvoiceValue.Text = SW.SWGet_NameTwo("value", "ViwWoNoComplaintValue", "InvoiceNo", TxtInvoiceNo.Text, "WoNo", txtWoNo.Text);
                        CodeGen();
                        break;
                    case "EditEntryNo":
                        TxtSWoNo.Text = FrmViewNew.listvar;
                      
                        break;
                    case "EditCustomerCode":
                        TxtSCustomerCode.Text = FrmViewNew.listvar;
                      
                        break;
                   
                }


            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        //public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        //{
        //    switch (SWOT_MFG.MdlAuto.Tmpfield)
        //    {

        //        case "Part":
        //            int k = 0;
        //            k = FlexGrdCustEnquiry.Rows.Count - 1;

        //            for (int i = 0; i < FrmViewNew.DtList.Rows.Count; i++)
        //            {
        //                if (SW.SWFlexGridCheckReapted(FlexGrdCustEnquiry, FrmViewNew.DtList.Rows[i]["ListSubVar"].ToString(), 1))
        //                {
        //                    FlexGrdCustEnquiry.Rows.Add();
        //                    FlexGrdCustEnquiry[i + k, 1] = FrmViewNew.DtList.Rows[i]["listvar"].ToString();
        //                    FlexGrdCustEnquiry[i + k, 2] = FrmViewNew.DtList.Rows[i]["ListSubVar"].ToString();
        //                    FlexGrdCustEnquiry[i + k, 3] = FrmViewNew.DtList.Rows[i]["ListSubVar1"].ToString();
        //                    if (FrmViewNew.DtList.Rows[i]["ListSubVar2"].ToString() != "")
        //                    {
        //                        FlexGrdCustEnquiry[i + k, 5] = FrmViewNew.DtList.Rows[i]["ListSubVar2"].ToString();
        //                    }
        //                    else
        //                    {
        //                        FlexGrdCustEnquiry[i + k, 5] = "0.00";
        //                    }


        //                }
        //                else
        //                {
        //                    MessageBox.Show("This Item Code Already Exist", SW.strCompanyName);
        //                }

        //            }

        //            SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
        //            FlexGrdCustEnquiry.Col = 5;
        //            break;
               
        //    }

        //}

        private void LblReason_Click(object sender, EventArgs e)
        {

        }

        private void txtWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("WoNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
            FrmV.ShowDialog(this);
        }

        private void txtWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("WoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("WoNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Location");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
            FrmV.ShowDialog(this);
        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FlexGrdCustEnquiry_DoubleClick(object sender, EventArgs e)
        {
            //if (FlexGrdCustEnquiry.ColSel == 1)
            //{
            //    Callsearch("Part");
            //    SWOT_MFG.FrmViewNewCall FrmV = new SWOT_MFG.FrmViewNewCall(this, "CustomerCompliant");
            //    FrmV.ShowDialog(this);

            //}
        }

        private void FlexGrdCustEnquiry_KeyDown(object sender, KeyEventArgs e)
        {
            int selectedRow = FlexGrdCustEnquiry.Row;

            if (FlexGrdCustEnquiry.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    //if ((int)e.KeyCode == keyCode)
                    //{
                    //    Callsearch("Part");
                    //    SWOT_MFG.FrmViewNewCall FrmV = new SWOT_MFG.FrmViewNewCall(this, "CustomerCompliant");
                    //    FrmV.ShowDialog(this);
                    //}
                    
                }
                
            }

            if (e.KeyCode == Keys.F2)
            {
                if (FlexGrdCustEnquiry.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGrdCustEnquiry);
                    SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
                }
            }
            if (FlexGrdCustEnquiry.ColSel == 10)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = FlexGrdCustEnquiry.RowSel;
                    int Col = FlexGrdCustEnquiry.ColSel;

                    FlexGrdCustEnquiry.Clear(ClearFlags.Content, Row, Col);

                }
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
                SW.SWRowHeaderNocomp(FlexGrdCustEnquiry);
            }


        }

        private void FlexGrdCustEnquiry_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                //if (FlexGrdCustEnquiry.ColSel == 1)
                //{
                //    Callsearch("Part");
                //    SWOT_MFG.FrmViewNewCall FrmV = new SWOT_MFG.FrmViewNewCall(this, "CustomerCompliant");
                //    FrmV.ShowDialog(this);
                //}
               
            }
        }

        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    StrAction = "Save";
                    CmbStatus.Text = "Open";
                    //CodeGen();
                }
                else
                {
                    StrAction = "Update";
                }
                if (TxtLocationCode.Text == "")
                {
                    MessageBox.Show("Location  Should not be Empty", SW.strCompanyName);
                    TxtLocationCode.Focus();
                    return;
                }
                if (Data == "1")
                {
                    if (TxtReason.Text == "")
                    {
                        MessageBox.Show("Action Taken Should not be Empty");
                        return;
                    }
                }
                
                if (SW.ValidateForm(this))
                {
                    if (SW.SWFlxGridValidate(FlexGrdCustEnquiry))
                    {
                        if (BtnSubmit.Text == "&Submit")
                        {
                            if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                            {
                                ChangeRecord(StrAction);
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
            }

            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
        private void InsertTable(string Type)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            string com;
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            com = TxtLocationCode.Text + TxtEntryNo.Text;
            if (StrAction == "Update")
            {

                com = TxtLocationCode.Text + TxtEntryNo.Text +"/"+ txtAccYear.Text;
                
            }
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("EntryNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("CustSLNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("PartName", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("DetailsOfComplaint", typeof(string)));
            DtData.Columns.Add(new DataColumn("Justified", typeof(string)));
          
            Approveditem = "";
            for (int i = 0; i < FlexGrdCustEnquiry.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["EntryNo"] = Convert.ToString(com);
                DRow["CustSLNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 1]);
                DRow["PartNo"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 2]);
                DRow["PartName"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 3]);
                DRow["Qty"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 4]);
                DRow["Rate"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 5]);
                DRow["Amount"] = Convert.ToDouble(FlexGrdCustEnquiry[i + 1, 6]).ToString("0.00");
                DRow["DetailsOfComplaint"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 7]);
                DRow["Justified"] = Convert.ToString(FlexGrdCustEnquiry[i + 1, 8]);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            DtAllocate7 = DtData7;
            DtAllocate8 = DtData8;
            DtInsert = BL.CustomerComplaint(com.ToString(),TxtEntryDate.Text, txtWoNo.Text,TxtWoDt.Text, TxtIncMat.Text, txtAccYear.Text,  txtCustOrdNo.Text, TxtCustOrderDt.Text,
            TxtQuotNo.Text, TxtQuotDate.Text, CmbOrderType.Text, TxtSubTotal.Text,TxtLotSize.Text,
            TxtInvoiceValue.Text,TxtReason.Text,
            SWOT_MFG.MdlAuto.StrUserName, SW.SWDateNow().ToString(), TxtCustcode.Text, CmbStatus.Text, TxtLocationCode.Text, TxtApprovedBy.Text, TxtPOValidtill.Text,
             CmbContractType.Text, CmbSalesType.Text, SW.SWDateNow().ToString(), SWOT_MFG.MdlAuto.StrUserName,
              cmbType.Text, TxtReceivedFrom.Text,TxtReceivedByName.Text,
            CmbBussiness.Text, DtAllocate, Type,DtAllocate7,DtAllocate8,TxtInvoiceNo.Text,TxtInvoiceDate.Text
            );

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    MessageBox.Show("" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    MessageBox.Show("Approved Successfully");
                }
             
               
              
                DtData.Rows.Clear();
                FlexGrdCustEnquiry.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Marketing", "Customer Work Order GST");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                CmbOrderType.Focus();
                FillGrid("FillGrid");
                FlexGrdCustEnquiry.Rows.Count = 2;
                TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
               
                LblReason.Visible = false;
                TxtReason.Visible = false;
                CmbSalesType.SelectedIndex = -1;
                CmbContractType.SelectedIndex = -1;
                CmbOrderType.Enabled = true;
                CmbBussiness.SelectedIndex = -1;
                GrdFeasibilityRev.Rows.Clear();
                TxtLocationCode.Text = "GGPL-C001";
                TxtLocationName.Text = "GOODRICH GASKET PRIVATE LIMITED";
                TxtApprovedBy.Text = MdlAuto.StrUserName;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void DisplayHeaderTable(String EntryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectCustComplaint("SelectHd",EntryNo, "", "", "", "", "", "", "");
                if (dt.Rows.Count > 0)
                {
                    TxtEntryDate.Text = dt.Rows[0]["EntryDate"].ToString();
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();
                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                    CmbOrderType.Text = dt.Rows[0]["PoType"].ToString();
                    cmbType.Text = dt.Rows[0]["TypeofMode"].ToString();
                    TxtIncMat.Text = dt.Rows[0]["IncNo"].ToString();
                    txtAccYear.Text = dt.Rows[0]["AccYear"].ToString();
                    txtWoNo.Text = dt.Rows[0]["WoNo"].ToString();
                     if (Convert.ToString(dt.Rows[0]["WoDate"]) == "")
                    {
                        TxtWoDt.Text = "";
                    }
                    else
                    {
                        TxtWoDt.Text = (Convert.ToDateTime(dt.Rows[0]["WoDate"]).ToString("dd/MM/yyyy"));
                    }
                   
                 
                
                    CmbBussiness.Text = dt.Rows[0]["Bussiness"].ToString();
                     TxtQuotNo.Text = dt.Rows[0]["QuotationNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["QuotationDate"]) == "")
                    {
                        TxtQuotDate.Text = "";
                    }
                    else
                    {
                        TxtQuotDate.Text = (Convert.ToDateTime(dt.Rows[0]["QuotationDate"]).ToString("dd/MM/yyyy"));
                    }
                  txtCustOrdNo.Text = dt.Rows[0]["CustPoNo"].ToString();
                    if (Convert.ToString(dt.Rows[0]["CustPoDate"]) == "")
                    {
                        TxtCustOrderDt.Text = "";
                    }
                    else
                    {
                        TxtCustOrderDt.Text = (Convert.ToDateTime(dt.Rows[0]["CustPoDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtCustcode.Text = dt.Rows[0]["CustomerCode"].ToString();
                    TxtCustName.Text = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", dt.Rows[0]["CustomerCode"].ToString());
                     CmbContractType.Text = dt.Rows[0]["ContractType"].ToString();
                    CmbSalesType.Text = dt.Rows[0]["SalesType"].ToString();
                    TxtReceivedFrom.Text = dt.Rows[0]["ReceivedFrom"].ToString();
                   
                    TxtReceivedByName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", dt.Rows[0]["ReceivedBy"].ToString());
                    CmbStatus.Text = dt.Rows[0]["Status"].ToString();
                   TxtLotSize.Text= dt.Rows[0]["LotSize"].ToString();
                    TxtSubTotal.Text = dt.Rows[0]["Subtotal"].ToString();
                    TxtInvoiceNo.Text = dt.Rows[0]["InvoiceNo"].ToString();
                    TxtInvoiceDate.Text = dt.Rows[0]["InvoiceDate"].ToString();
                    TxtInvoiceValue.Text = dt.Rows[0]["WoValue"].ToString();
                    if (Convert.ToString(dt.Rows[0]["PovalidTill"]) == "")
                    {
                        TxtPOValidtill.Text = "";
                    }
                    else
                    {
                        TxtPOValidtill.Text = (Convert.ToDateTime(dt.Rows[0]["PovalidTill"]).ToString("dd/MM/yyyy"));
                    }

                 
                    
                 
                   
                    TxtApprovedBy.Text = dt.Rows[0]["ApprovedBy"].ToString();


                    TxtReason.Text = dt.Rows[0]["ActionTaken"].ToString();
                    CmbOrderType.Enabled = false;
                  
                
                }
                CalTotal();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        public void DisplayDtTable(string EntryNo)
        {
            try
            {
                DataTable dt = new DataTable();
                dt = BL.SelectCustComplaint("SelectDt", EntryNo, "", "", "", "", "", "", "");
                int row = dt.Rows.Count;
                FlexGrdCustEnquiry.Rows.Count = 1;
                if (row > 0)
                {
                    for (int i = 0; i < row; i++)
                    {
                        FlexGrdCustEnquiry.Rows.Add();
                        FlexGrdCustEnquiry[i + 1, 1] = dt.Rows[i]["CustSLNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 2] = dt.Rows[i]["PartNo"].ToString();
                        FlexGrdCustEnquiry[i + 1, 3] = dt.Rows[i]["PartName"].ToString();
                        FlexGrdCustEnquiry[i + 1, 4] = dt.Rows[i]["Qty"].ToString();
                        FlexGrdCustEnquiry[i + 1, 5] = dt.Rows[i]["Rate"].ToString();
                        FlexGrdCustEnquiry[i + 1, 6] = dt.Rows[i]["Amount"].ToString();
                        FlexGrdCustEnquiry[i + 1, 7] = dt.Rows[i]["DetailsOfComplaint"].ToString();
                        FlexGrdCustEnquiry[i + 1, 8] = dt.Rows[i]["Justified"].ToString();
                       
                    }
                }
               
                CalTotal();
                SW.SWRowHeaderNoComp(FlexGrdCustEnquiry);
                FlexGrdCustEnquiry.AutoSizeCol(3);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }


        public void DisplayDtTable1(string EntryNo)
        {
            DataTable dt = new DataTable();
            GrdFeasibilityRev.RowCount = 1;
            dt = BL.SelectCustComplaint("SelectUpload", EntryNo, "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnEntryNo.Text = dt.Rows[i]["InnEntryNo"].ToString();
                    if (dt.Rows[i]["InnEntryDate"].ToString() != "")
                    {
                        TxtInnerEntryDate.Text = Convert.ToDateTime(dt.Rows[i]["InnEntryDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtInnerEntryDate.Text = "";
                    }
                    TxtInnerCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnerCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnWoNo.Text = dt.Rows[i]["InnWoNo"].ToString();
                    TxtInnWoDate.Text = dt.Rows[i]["InnWODate"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                }
                DtData7 = dt.Copy();
                
            }
            
            SW.SWRowHeaderNo(GrdFeasibilityRev);
        }


        public void DisplayDtTable2(string EntryNo)
        {
            DataTable dt = new DataTable();
            GrdFeasibilityRev.RowCount = 1;
            dt = BL.SelectCustComplaint("SelectUpload1", EntryNo, "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnEntryNo.Text = dt.Rows[i]["InnAppEntryNo"].ToString();
                    if (dt.Rows[i]["InnAppEntryDate"].ToString() != "")
                    {
                        TxtInnerEntryDate.Text = Convert.ToDateTime(dt.Rows[i]["InnAppEntryDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtInnerEntryDate.Text = "";
                    }
                    TxtInnerCustCode.Text = dt.Rows[i]["InnAppCustomerCode"].ToString();
                    TxtInnerCustName.Text = dt.Rows[i]["InnAppCustomerName"].ToString();
                    TxtInnWoNo.Text = dt.Rows[i]["InnAppWoNo"].ToString();
                    TxtInnWoDate.Text = dt.Rows[i]["InnAppWODate"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();

                }
               DtData8 = dt.Copy();
            }

            SW.SWRowHeaderNo(GrdFeasibilityRev);
        }

        private void DisplayEnquiryFeasibility()
        {
            GrdFeasibilityRev.Rows.Clear();
            dt = BL.SelectCustComplaint("SelectUpload", TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text , "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdFeasibilityRev.Rows.Add();
                    TxtInnEntryNo.Text = dt.Rows[i]["InnEntryNo"].ToString();
                    if (dt.Rows[i]["InnEntryDate"].ToString() != "")
                    {
                        TxtInnerEntryDate.Text = Convert.ToDateTime(dt.Rows[i]["InnEntryDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtInnerEntryDate.Text = "";
                    }
                    TxtInnerCustCode.Text = dt.Rows[i]["InnCustomerCode"].ToString();
                    TxtInnerCustName.Text = dt.Rows[i]["InnCustomerName"].ToString();
                    TxtInnWoNo.Text = dt.Rows[i]["InnWoNo"].ToString();
                    TxtInnWoDate.Text = dt.Rows[i]["InnWODate"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdFeasibilityRev.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                    GrdFeasibilityRev.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdFeasibilityRev);
        }


        private void DisplayEnquiryFeasibility1()
        {
            GrdCustCompApp.Rows.Clear();
            dt = BL.SelectCustComplaint("SelectUpload1", TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text, "", "", "", "", "", "", "");
            int row = dt.Rows.Count;
            if (row > 0)
            {
                for (int i = 0; i <= dt.Rows.Count - 1; i++)
                {
                    GrdCustCompApp.Rows.Add();
                    TxtInnAppEntryNo.Text = dt.Rows[i]["InnAppEntryNo"].ToString();
                    if (dt.Rows[i]["InnAppEntryDate"].ToString() != "")
                    {
                        TxtAppEntryDate.Text = Convert.ToDateTime(dt.Rows[i]["InnAppEntryDate"]).ToString("dd/MM/yyyy");
                    }
                    else
                    {
                        TxtAppEntryDate.Text = "";
                    }
                    TxtInnAppCustCode.Text = dt.Rows[i]["InnAppCustomerCode"].ToString();
                    TxtInnAppCustName.Text = dt.Rows[i]["InnAppCustomerName"].ToString();
                    TxtInnAppWoNo.Text = dt.Rows[i]["InnAppWoNo"].ToString();
                    TxtInnAppWoDate.Text = dt.Rows[i]["InnAppWODate"].ToString();
                    GrdCustCompApp.Rows[i].Cells[0].Value = dt.Rows[i]["DocNo"].ToString();
                    GrdCustCompApp.Rows[i].Cells[1].Value = dt.Rows[i]["DocName"].ToString();
                    //GrdCustEnq.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                    //MemoryStream ms = new MemoryStream((byte[])dt.Rows[0]["DocUpload"]);
                    GrdCustCompApp.Rows[i].Cells[4].Value = dt.Rows[i]["DocUpload"].ToString();
                }
            }
            SW.SWRowHeaderNo(GrdCustCompApp);
        }
        private void TxtSWoNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditEntryNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
            FrmV.ShowDialog(this);
        }

        private void TxtSWoNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditEntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSWoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditEntryNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void TxtSCustomerCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("EditCustomerCode");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
            FrmV.ShowDialog(this);
        }

        private void TxtSCustomerCode_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("EditCustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtSCustomerCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("EditCustomerCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid("FillGrid");
            SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
            DTP4.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
            TxtSWoNo.Clear();
            TxtSCustomerCode.Clear();
        }
        private void FillGrid(string Event)
        {

            FlexEditWO.Rows.Count = 1;
            DataTable dt = new DataTable();
            if (Event == "FillGrid")
            {
                dt = BL.SelectCustComplaint("FillGrid", "", "", "", "", "", MdlAuto.StrAccYear, "", "");
            }
            if (Event == "Get")
            {
                dt = BL.SelectCustComplaint("Get", TxtSWoNo.Text, TxtSCustomerCode.Text, "", TxtFrom.Text, TxtTo.Text, "", "", "");
            }
            //else if (Event == "FillGrid1")
            //{
            //    dt = BL.SelectCustComplaint(TxtSWoNo.Text, "", TxtSCustomerCode.Text, TxtSPartNo.Text, "FillGrid1", MdlAuto.StrAccYear, TxtFrom.Text, TxtTo.Text, CurrentPageIndex.ToString(), CmbPageSize.Text, "");
            //}
            FillData(dt, Event);
        }
        private void FillData(DataTable Filldt, String Event)
        {
            FlexEditWO.Rows.Count = 1;
            if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexEditWO.Rows.Add();

                    FlexEditWO[i + 1, 1] = Filldt.Rows[i]["EntryNo"].ToString();
                    FlexEditWO[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["EntryDate"]).ToString("dd/MM/yyyy");
                    FlexEditWO[i + 1, 3] = Filldt.Rows[i]["CustomerCode"].ToString();
                    FlexEditWO[i + 1, 4] = SW.SWGet_Name("CustomerName", "Tbl_CustomerHt", "CustomerCode", Filldt.Rows[i]["CustomerCode"].ToString());
                    FlexEditWO[i + 1, 5] = Filldt.Rows[i]["ContractType"].ToString();
                    FlexEditWO[i + 1, 6] = Filldt.Rows[i]["SalesType"].ToString();
                    FlexEditWO[i + 1, 7] = Filldt.Rows[i]["Status"].ToString();

                }
            }
            if (Event != "FillGrid1")
            {
                SW.SWRowHeaderNocomp(FlexEditWO);
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            FillGrid("Get");
        
        }

        private void FlexEditWO_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexEditWO.MouseRow > 0)
                {
                    int selectedRow = FlexEditWO.Row;
                    if (selectedRow >= 1)
                    {
                        if (Convert.ToString(FlexEditWO[selectedRow, 1]) != "")
                        {
                            if (FlexEditWO.ColSel == 8)
                            {
                               
                                StrAction = "Update";
                                BtnSubmit.Text = "&Update";
               
                                string sp = (Convert.ToString(FlexEditWO[selectedRow, 1]));
                                string[] sps;
                                sps = sp.Split("/".ToCharArray());
                                //if (Convert.ToDateTime(FlexEditWO[selectedRow, 2]) < Convert.ToDateTime("2017-11-20"))
                                //{
                                //    TxtEntryNo.Text = Convert.ToString(FlexEditWO[selectedRow, 1]).Substring(sps[0].Length - 6, 6);
                                //}
                                //else
                                //{
                                //    TxtEntryNo.Text = Convert.ToString(FlexEditWO[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                                //}
                                if (Convert.ToDateTime(FlexEditWO[selectedRow, 2]) < Convert.ToDateTime("2017-11-20"))
                                {
                                    TxtEntryNo.Text = Convert.ToString(FlexEditWO[selectedRow, 1]).Substring(sps[0].Length - 5, 5);
                                }
                                else
                                {
                                    TxtEntryNo.Text = Convert.ToString(FlexEditWO[selectedRow, 1]).Substring(sps[0].Length - 6, 6);
                                }
                               String Status = Convert.ToString(FlexEditWO[selectedRow, 7]);
                                DisplayHeaderTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTable(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTable1(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                DisplayDtTable2(Convert.ToString(FlexEditWO[selectedRow, 1]));
                                SW.SWFormButtonStatus(this, "Update");
                                tabControl1.SelectedTab = Add;
                                TxtQuotNo.Focus();
                                FlexEditWO.Col = 1;
                                digit();
                                
                            }
                            else if (FlexEditWO.ColSel == 9)
                            {
                               
                                FlexEditWO.Col = 1;
                                string EntryNo = Convert.ToString(FlexEditWO[selectedRow, 1]);



                                String S1 = SW.SWGet_Name("Status", "Tbl_CustComplaintHd", "EntryNo", EntryNo);
                                if (S1 == "Closed")
                                {
                                    MessageBox.Show("This Customer Complaint Register  Already Approved");
                                    return;
                                }
                                            if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                            {
                                                String StrDeleteErrorResult;
                                                DataTable DeleteDtData = new DataTable();
                                                DeleteDtData = BL.SelectCustComplaint("Delete", Convert.ToString(FlexEditWO[selectedRow, 1]), "", "", MdlAuto.StrUserName, "", "", "", "");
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
                                                   
                                                    FillGrid("FillGrid");
                                                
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
                            else
                            {
                                //MessageBox.Show("This Entry Already Deleted", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                FillGrid("FillGrid");
                                StrAction = "Save";
                                SW.SWFormButtonStatus(this, "Save");
                              
                            }
                        
                    


                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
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
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        SW.AccyearValidation(TxtFrom, TxtTo, DTP4, DTP5);
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                     
                        if (BtnSubmit.Text == "&Submit")
                        {
                           
                            CmbStatus.Enabled = true;
                          
                        }
                        else
                        {
                          
                            CmbStatus.Enabled = true;
                           
                        }

                       
                        FlexGrdCustEnquiry.Rows.Count = 2;
                        FillGrid("FillGrid");
                        TxtApprovedBy.Text = MdlAuto.StrUserName;
                      
                        TxtLocationCode.Text = "GGPL-C001";
                        TxtLocationName.Text = "GOODRICH GASKET PRIVATE LIMITED";
                    }
                    else
                    {
                        FillGrid("FillGrid");
                      
                        if (BtnSubmit.Text == "&Submit")
                        {
                            CmbOrderType.Enabled = true;
                            CmbStatus.Enabled = true;
                            TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                            FillGrid("FillGrid");
                        }

                        else
                        {
                            CmbOrderType.Enabled = false;
                            
                            CmbStatus.Enabled = true;
                            FillGrid("FillGrid");
                        }
                        TxtApprovedBy.Text = MdlAuto.StrUserName;
                        
                        TxtLocationCode.Text = "GGPL-C001";
                        TxtLocationName.Text = "GOODRICH GASKET PRIVATE LIMITED";
                       
                    }
                }
                else
                {

                    if (StrAction == "Cancel")
                    {
                        FlexGrdCustEnquiry.Rows.Count = 1;
                        SW.SWCntrlsClear(this);
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                     
                        if (BtnSubmit.Text == "&Submit")
                        {
                            CmbOrderType.Enabled = true;
                        }
                        else
                        {
                            CmbOrderType.Enabled = false;
                        }
                        FillGrid("FillGrid");
                        FlexGrdCustEnquiry.Rows.Count = 2;
                        TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                       
                        TxtLocationCode.Text = "GGPL-C001";
                        TxtLocationName.Text = "GOODRICH GASKET PRIVATE LIMITED";
                    }
                    TxtApprovedBy.Text = MdlAuto.StrUserName;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmCustomerComplaint_Load(object sender, EventArgs e)
        {
            SW.AccyearValidation(TxtFrom, TxtTo, DTP5, DTP4);
            TxtLocationCode.Text = "GGPL-C001";
            TxtLocationName.Text = "GOODRICH GASKET PRIVATE LIMITED";
            if (BtnSubmit.Text == "&Submit")
            {
                CodeGen();
            }
            CmbStatus.Text = "Open";

            if (Data != "1")
            {
                DtData7.Columns.Add(new DataColumn("InnEntryNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnEntryDate", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnCustomerCode", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnCustomerName", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnWoNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("InnWoDate", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocNo", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocName", typeof(String)));
                DtData7.Columns.Add(new DataColumn("DocUpload", typeof(String)));
            }
                //DtData8.Columns.Add(new DataColumn("InnAppEntryNo", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("InnAppEntryDate", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("InnAppCustomerCode", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("InnAppCustomerName", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("InnAppWoNo", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("InnAppWODate", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("DocNo", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("DocName", typeof(String)));
                //DtData8.Columns.Add(new DataColumn("DocUpload", typeof(String)));
            
            if (Data == "1")
            {

                label17.Visible = true;
                CmbStatus.Visible = true;
                label44.Visible = true;
                TxtApprovedBy.Visible = true;
                LblReason.Visible = true;
                TxtReason.Visible = true;
                BtnApprovalUpload.Visible = true;
            }
            else
            {
                label17.Visible = false;
                CmbStatus.Visible = false;
                label44.Visible = false;
                TxtApprovedBy.Visible = false;
                LblReason.Visible = false;
                TxtReason.Visible = false;
                BtnApprovalUpload.Visible = false;
            }
            TxtApprovedBy.Text = MdlAuto.StrUserName;

          
        }

        private void FlexGrdCustEnquiry_Leave(object sender, EventArgs e)
        {
            CalTotal();
            //int CurrentRow = FlexGrdCustEnquiry.Row;
            //if (FlexGrdCustEnquiry.ColSel == 5 || FlexGrdCustEnquiry.ColSel == 4)
            //{
            //    String S = SW.SWGet_NameTwo("Qty", "ViwinvoiceQty", "InvoiceNo", TxtInvoiceNo.Text, "WoNo", txtWoNo.Text);
            //    Double D = Convert.ToDouble(S);
            //    if (Convert.ToDouble(FlexGrdCustEnquiry[CurrentRow, 4]) > D)
            //    {
            //        FlexGrdCustEnquiry[CurrentRow, 4] = "0.00";
            //        MessageBox.Show("Customer Complaint Qty Should not be greater than InvoiceQty");
            //    }
            //}
        }

        private void FlexGrdCustEnquiry_LeaveCell(object sender, EventArgs e)
        {
            CalTotal();
            int CurrentRow=FlexGrdCustEnquiry.Row;
            if (FlexGrdCustEnquiry.ColSel == 5 || FlexGrdCustEnquiry.ColSel == 4)
            {
                String S = SW.SWGet_NameFour("Qty", "ViwinvoiceQty", "InvoiceNo", TxtInvoiceNo.Text, "WoNo", txtWoNo.Text, "PartCode", Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 2]), "CustSLNo", Convert.ToString(FlexGrdCustEnquiry[CurrentRow, 1]));
                Double D = Convert.ToDouble(S);
                if (Convert.ToDouble(FlexGrdCustEnquiry[CurrentRow, 4]) > D)
                {
                    FlexGrdCustEnquiry[CurrentRow, 4] = "0.00";
                    MessageBox.Show("Customer Complaint Qty Should not be greater than InvoiceQty");
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            tabControl1.Visible = false;
            groupBox2.Visible = false;
            groupBox3.Visible = true;
            BtnOk.Enabled = true;
            BtnInnCancel.Enabled = true;
            TxtInnEntryNo.ReadOnly = true;
            TxtInnerEntryDate.ReadOnly = true;
            TxtInnerCustCode.ReadOnly = true;
            TxtInnerCustName.ReadOnly = true;
            TxtInnWoNo.ReadOnly = true;
            TxtInnWoDate.ReadOnly = true;
            //GrdFeasibilityRev.RowCount = 1;
            GrdFeasibilityRev.ReadOnly = false;
            //GrdFeasibilityRev.Rows.Clear();

            if (BtnUpload.Text == "&AttachedUpload")
            {

                if (BtnSubmit.Text == "&Submit")
                {
                    TxtInnEntryNo.Text = TxtLocationCode.Text + TxtEntryNo.Text;
                    TxtInnerEntryDate.Text = TxtEntryDate.Text;
                    TxtInnerCustCode.Text = TxtCustcode.Text;
                    TxtInnerCustName.Text = TxtCustName.Text;
                    TxtInnWoNo.Text = txtWoNo.Text;
                    TxtInnWoDate.Text = TxtWoDt.Text;
                    GrdFeasibilityRev.Rows.Clear();

                }
                //GrdFeasibilityRev.RowCount = 1;
                else
                {

                    DisplayEnquiryFeasibility();
                }
            }
            
            
        }

        private void BtnOk_Click(object sender, EventArgs e)
        {
            InnerDataDel(DtData7);
            if (BtnUpload.Text == "&AttachedUpload")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryUpload();
                }
                else if (BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryFeasibility();
                }
            }
            tabControl1.Visible = true;
            groupBox1.Visible = true;
            groupBox3.Visible = false;
        }

        private void InnerDataDel(DataTable DT1)
        {
            try
            {
                //int CurrentRow = GrdItemsReq.RowSel;
                string VntGrnNo;
                VntGrnNo = txtWoNo.Text;
                string EntryNo;
                EntryNo = TxtLocationCode.Text + TxtEntryNo.Text;
                if (StrAction == "Update")
                {

                    EntryNo = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;

                }
               
                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {
                       

                        if ((DtData7.Rows[j - 1]["InnEntryNo"].ToString() == TxtInnEntryNo.Text) && (DtData7.Rows[j - 1]["InnWoNo"].ToString() == TxtInnWoNo.Text))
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

        private void InnerDataDel1(DataTable DT1)
        {
            try
            {
                //int CurrentRow = GrdItemsReq.RowSel;
                string VntGrnNo;
                VntGrnNo = txtWoNo.Text;
                string EntryNo;
                EntryNo = TxtLocationCode.Text + TxtEntryNo.Text;
                if (StrAction == "Update")
                {

                    EntryNo = TxtLocationCode.Text + TxtEntryNo.Text + '/' + txtAccYear.Text;

                }

                int j = 0;
                j = DT1.Rows.Count;
                if ((j > 0))
                {
                    while ((j > 0))
                    {


                        if ((DtData8.Rows[j - 1]["InnAppEntryNo"].ToString() == TxtInnEntryNo.Text) && (DtData8.Rows[j - 1]["InnAppWoNo"].ToString() == TxtInnWoNo.Text))
                        {
                            DtData8.Rows.Remove(DtData8.Rows[j - 1]);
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

        private void DisplayEnquiryUpload()
        {




            for (int i = 0; i < GrdFeasibilityRev.RowCount - 1; i++)
            {
                DRow7 = DtData7.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                DRow7["InnEntryNo"] = TxtInnEntryNo.Text;
                DRow7["InnEntryDate"] = TxtInnerEntryDate.Text;
                DRow7["InnCustomerCode"] = TxtInnerCustCode.Text;
                DRow7["InnCustomerName"] = TxtInnerCustName.Text;
                DRow7["InnWoNo"] = TxtInnWoNo.Text;
                DRow7["InnWODate"] = TxtInnWoDate.Text;

                DRow7["DocNo"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[0].Value);
                DRow7["DocName"] = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value);
                if (Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[4].Value) != "")
                {
                    String Path = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[4].Value);
                    string item = Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value);

                    FileCopy1(Path, item, Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value));
                    FileCopy3(Path, item, Convert.ToString(GrdFeasibilityRev.Rows[i].Cells[1].Value));
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow7["DocUpload"] = Convert.ToString(UplodeFile);
                }
                //DRow7["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                DtData7.Rows.Add(DRow7);
                DtAllocate7 = DtData7;
            }

            SW.SWRowHeaderNo(GrdFeasibilityRev);
        }


        private void DisplayEnquiryUpload1()
        {




            for (int i = 0; i < GrdCustCompApp.RowCount - 1; i++)
            {
                DRow8 = DtData8.NewRow();
                //int CurrentRow = GrdCustEnq.RowCount;
                DRow8["InnAppEntryNo"] = TxtInnAppEntryNo.Text;
                DRow8["InnAppEntryDate"] = TxtAppEntryDate.Text;
                DRow8["InnAppCustomerCode"] = TxtInnAppCustCode.Text;
                DRow8["InnAppCustomerName"] = TxtInnAppCustName.Text;
                DRow8["InnAppWoNo"] = TxtInnAppWoNo.Text;
                DRow8["InnAppWODate"] = TxtInnAppWoDate.Text;

                DRow8["DocNo"] = Convert.ToString(GrdCustCompApp.Rows[i].Cells[0].Value);
                DRow8["DocName"] = Convert.ToString(GrdCustCompApp.Rows[i].Cells[1].Value);
                if (Convert.ToString(GrdCustCompApp.Rows[i].Cells[4].Value) != "")
                {
                    String Path = Convert.ToString(GrdCustCompApp.Rows[i].Cells[4].Value);
                    string item = Convert.ToString(GrdCustCompApp.Rows[i].Cells[1].Value);
                    FileCopy2(Path, item,Convert.ToString(GrdCustCompApp.Rows[i].Cells[1].Value));
                    FileCopy4(Path, item, Convert.ToString(GrdCustCompApp.Rows[i].Cells[1].Value));
                    //  DRow["DrawingNoPath"] = Convert.ToString(flowgrid.Rows[i].Cells[18].Value);
                    DRow8["DocUpload"] = Convert.ToString(UplodeFile);
                }
                //DRow7["DocUpload"] = Convert.ToString(GrdCustEnq.Rows[i].Cells[4].Value);

                DtData8.Rows.Add(DRow8);
                DtAllocate8 = DtData8;
            }

            SW.SWRowHeaderNo(GrdCustCompApp);
        }
        private void FileCopy1(string filepath, string Item,String DocName)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string EntryNo;
                    int CurrentRow = GrdFeasibilityRev.RowCount;
                    
                    string WoNo = Convert.ToString(txtWoNo.Text).Substring(9,6);
                   // string DocName = Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[1].Value);
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    EntryNo = Convert.ToString(TxtEntryNo.Text).Substring(0,6);


                    string fileName = EntryNo + DocName;
                    //       +FileExtension;
                     string sourcePath = filepath;
                     string targetPath = MdlAuto.ini_Path + "CustomerComplaints";
                     str = targetPath;
                   // string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerComplaints";
                    //if (str.Contains("192.168.1.242"))
                    //{
                    //    str = str.Replace("192.168.1.242", "192.168.1.222");
                    //}
                    //else
                    //{
                    //    str = str.Replace("192.168.1.222", "192.168.1.242");
                    //}
                    //if (str.Contains("192.168.1.242"))
                    //{
                    //    str = str.Replace("DB Backup & Restore", "Share");
                    //}
                    //else
                    //{
                    //    str = str.Replace("Share", "DB Backup & Restore");
                    //}
                     if (str.Contains("192.168.2.101"))
                     {
                         str = str.Replace("192.168.2.101", "192.168.1.93");
                     }
                     else
                     {
                         str = str.Replace("192.168.1.93", "192.168.2.101");
                     }
                     if (str.Contains("192.168.2.101"))
                     {
                         str = str.Replace("swot", "swot erp sw");
                     }
                     else
                     {
                         str = str.Replace("swot erp sw", "swot");
                     }
                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerComplaints\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        private void FileCopy3(string filepath, string Item, String DocName)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string EntryNo;
                    int CurrentRow = GrdFeasibilityRev.RowCount;

                    string WoNo = Convert.ToString(txtWoNo.Text).Substring(9, 6);
                    // string DocName = Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[1].Value);
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    EntryNo = Convert.ToString(TxtEntryNo.Text).Substring(0, 6);


                    string fileName = EntryNo + DocName;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    
                    string targetPath = str;
                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerComplaints\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }


        private void FileCopy2(string filepath, string Item,String DocName)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string EntryNo;

                    string WoNo = Convert.ToString(txtWoNo.Text).Substring(9, 6);

                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    EntryNo = Convert.ToString(TxtEntryNo.Text).Substring(0, 6);


                    string fileName = EntryNo + DocName;
                    //       +FileExtension;
                    string sourcePath = filepath;
                    string targetPath = MdlAuto.ini_Path + "CustomerComplaints";
                    str = targetPath;
                    // string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerComplaints";
                    //if (str.Contains("192.168.1.242"))
                    //{
                    //    str = str.Replace("192.168.1.242", "192.168.1.222");
                    //}
                    //else
                    //{
                    //    str = str.Replace("192.168.1.222", "192.168.1.242");
                    //}
                    //if (str.Contains("192.168.1.242"))
                    //{
                    //    str = str.Replace("DB Backup & Restore", "Share");
                    //}
                    //else
                    //{
                    //    str = str.Replace("Share", "DB Backup & Restore");
                    //}
                    if (str.Contains("192.168.2.101"))
                    {
                        str = str.Replace("192.168.2.101", "192.168.1.93");
                    }
                    else
                    {
                        str = str.Replace("192.168.1.93", "192.168.2.101");
                    }
                    if (str.Contains("192.168.2.101"))
                    {
                        str = str.Replace("swot", "swot erp sw");
                    }
                    else
                    {
                        str = str.Replace("swot erp sw", "swot");
                    }
                    //string targetPath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerApprovalComplaints";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerApprovalComplaints\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void FileCopy4(string filepath, string Item, String DocName)
        {
            try
            {



                if (Convert.ToString(filepath) != "")
                {
                    string Loc = TxtLocationCode.Text;
                    string EntryNo;
                    int CurrentRow = GrdFeasibilityRev.RowCount;

                    string WoNo = Convert.ToString(txtWoNo.Text).Substring(9, 6);
                    // string DocName = Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[1].Value);
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    EntryNo = Convert.ToString(TxtEntryNo.Text).Substring(0, 6);


                    string fileName = EntryNo + DocName;
                    //       +FileExtension;
                    string sourcePath = filepath;

                    string targetPath = str;
                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;
                    // flowgrid.Rows[i].Cells[18].Value = UplodeFile;
                    string ExsitFile = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\CustomerComplaints\\" + fileName + "." + sps.Last();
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
            catch (System.IO.IOException e)
            {
                Console.WriteLine(e.Message);
                return;
            }
        }
        private void BtnInnCancel_Click(object sender, EventArgs e)
        {
            tabControl1.Visible = true;
            groupBox1.Visible = true;
            GrdFeasibilityRev.RowCount = 1;
            TxtInnEntryNo.Clear();
            TxtInnerEntryDate.Clear();
            TxtInnerCustCode.Clear();
            TxtInnerCustName.Clear();
            TxtInnWoNo.Clear();
            TxtInnWoDate.Clear();
        }

        private void GrdFeasibilityRev_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog1.FileName;
                        String filename = DialogResult.ToString();
                        GrdFeasibilityRev.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdFeasibilityRev.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdFeasibilityRev.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdFeasibilityRev_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdFeasibilityRev, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdFeasibilityRev);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdFeasibilityRev.Rows.Insert(GrdFeasibilityRev.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdFeasibilityRev);
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void TxtInvoiceNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("InvoiceNo");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
            FrmV.ShowDialog(this);
        }

        private void TxtInvoiceNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("InvoiceNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtInvoiceNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("InvoiceNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CustomerCompliant");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void BtnApprovalUpload_Click(object sender, EventArgs e)
        {
            tabControl1.Visible = false;
            groupBox2.Visible = true;
            groupBox3.Visible = false;
            BtnOk.Enabled = true;
            BtnInnCancel.Enabled = true;
            TxtInnEntryNo.ReadOnly = true;
            TxtInnerEntryDate.ReadOnly = true;
            TxtInnerCustCode.ReadOnly = true;
            TxtInnerCustName.ReadOnly = true;
            TxtInnWoNo.ReadOnly = true;
            TxtInnWoDate.ReadOnly = true;
            //GrdFeasibilityRev.RowCount = 1;
            GrdCustCompApp.ReadOnly = false;
            //GrdFeasibilityRev.Rows.Clear();

            if (BtnApprovalUpload.Text == "&AttachAnalysis")
            {

                //if (BtnSubmit.Text == "&Submit")
                //{
                    TxtInnAppEntryNo.Text = TxtLocationCode.Text + TxtEntryNo.Text;
                    TxtAppEntryDate.Text = TxtEntryDate.Text;
                    TxtInnAppCustCode.Text = TxtCustcode.Text;
                    TxtInnAppCustName.Text = TxtCustName.Text;
                    TxtInnAppWoNo.Text = txtWoNo.Text;
                    TxtInnAppWoDate.Text = TxtWoDt.Text;
                    GrdCustCompApp.Rows.Clear();
                //}
                ////GrdFeasibilityRev.RowCount = 1;
                //else
                //{

                    DisplayEnquiryFeasibility1();
               // }
            }
            
        }

        private void BtnOk1_Click(object sender, EventArgs e)
        {
            InnerDataDel1(DtData8);
            if (BtnUpload.Text == "&AttachedUpload")
            {
                if (BtnSubmit.Text == "&Submit" || BtnSubmit.Text == "&Update")
                {
                    DisplayEnquiryUpload1();
                }
                else if (BtnSubmit.Text == "&Update")
                {
                   DisplayEnquiryFeasibility1();
                }
            }
            tabControl1.Visible = true;
            groupBox1.Visible = true;
            groupBox3.Visible = false;
        }

        private void BtnCancel1_Click(object sender, EventArgs e)
        {
            tabControl1.Visible = true;
            groupBox1.Visible = true;

            GrdCustCompApp.RowCount = 1;
            TxtInnAppEntryNo.Clear();
            TxtAppEntryDate.Clear();
            TxtInnAppCustCode.Clear();
            TxtInnAppCustName.Clear();
            TxtInnAppWoNo.Clear();
            TxtInnAppWoDate.Clear();
        }

        private void GrdCustCompApp_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            if (GrdCustCompApp.CurrentCell.ColumnIndex == 2)
            {

                if (Convert.ToString(GrdCustCompApp.CurrentRow.Cells[0].Value) != "")
                {
                    DialogResult result = openFileDialog2.ShowDialog(); // Show the dialog.
                    if (result == DialogResult.OK) // Test result.
                    {
                        string file = openFileDialog2.FileName;
                        String filename = DialogResult.ToString();
                        GrdCustCompApp.CurrentRow.Cells[4].Value = file;
                        FileExtension = Path.GetExtension(Convert.ToString(GrdCustCompApp.CurrentRow.Cells[4].Value));


                    }
                }
            }


            else if (GrdCustCompApp.CurrentCell.ColumnIndex == 3)
            {

                if (Convert.ToString(GrdCustCompApp.CurrentRow.Cells[0].Value) != "")
                {
                    //if (BtnSubmit.Text == "&Update")
                    //{
                    if (Convert.ToString(GrdCustCompApp.CurrentRow.Cells[4].Value) != "")
                    {
                        System.Diagnostics.Process.Start(Convert.ToString(GrdCustCompApp.CurrentRow.Cells[4].Value));
                    }
                    //   }
                }

            }
        }

        private void GrdCustCompApp_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWGridLastColRowGen(GrdCustCompApp, 0, 13);
                }
                if (e.KeyCode == Keys.F2)
                {

                    SW.STRowDelete(GrdCustCompApp);
                }
                if (e.KeyCode == Keys.F3)
                {
                    DataGridViewRow DataGrid = new DataGridViewRow();
                    GrdCustCompApp.Rows.Insert(GrdCustCompApp.CurrentRow.Index, DataGrid);
                }
                SW.SWRowHeaderNo(GrdCustCompApp);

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
                if (BtnSubmit.Text == "&Approval")
                {
                    StrAction = "Exit";
                }
                if (SW.SWCallSave(this, StrAction))
                {
                    if (BtnSubmit.Text == "&Approval")
                    {
                        SW.SWCallSave(this, "EXIT");
                        SW.SWFormButtonStatus(this, "Exit");

                    }
                   
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    CmbOrderType.Focus();
                  
                    FlexGrdCustEnquiry.Rows.Count = 2;
                    FillGrid("FillGrid");
                    TxtWoDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    CmbStatus.Text = "Pending";
                  
                    LblReason.Visible = false;
                    TxtReason.Visible = false;
                    CmbSalesType.SelectedIndex = -1;
                    CmbContractType.SelectedIndex = -1;
                    CmbOrderType.Enabled = true;
                    CmbBussiness.SelectedIndex = -1;
                    GrdCustCompApp.Rows.Clear();
                    GrdFeasibilityRev.Rows.Clear();
                    FlexGrdCustEnquiry.Rows.Count = 1;
                    TxtLocationCode.Text = "GGPL-C001";
                    TxtLocationName.Text = "GOODRICH GASKET PRIVATE LIMITED";
                    if (BtnSubmit.Text == "&Submit")
                    {
                        CodeGen();
                    }
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnRefresh_Click(object sender, EventArgs e)
        {
            TxtSWoNo.Clear();
            TxtSCustomerCode.Clear();
        }

        private void CmbStatus_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Update")
            {
                if (CmbStatus.Text == "Closed")
                {
                    CmbStatus.BackColor = Color.Green;
                    CmbStatus.SelectedItem = false;
                }
                else if (CmbStatus.Text == "Open")
                {
                    CmbStatus.BackColor = Color.OrangeRed;
                }

            }
        }

    }
}
