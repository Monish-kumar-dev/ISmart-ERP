using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Net;
using System.Net.Mail;
namespace SWOT_MFG
{
    public partial class FrmCashExpenses : Form
    {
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

        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "";
        SWOTCommonNew SW = new SWOTCommonNew();       
        Blayer BL = new Blayer();        
        int Count = 0;
        String StrAction, ErrorResult, Approveditem;
        int _intIncNo;
        DataSet DS = new DataSet();
        SqlDataAdapter SDA = new SqlDataAdapter();
        DataTable DtData1 = new DataTable();
        DataTable DtAllocatesch = new DataTable();
        int PageSize = 10;
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        string Approve = "";
        string po;

        public FrmCashExpenses(String CashExpenseNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            if (!String.IsNullOrEmpty(CashExpenseNo))
            {
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                string sp = (Convert.ToString(CashExpenseNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                TxtcashexpNo.Text = Convert.ToString(CashExpenseNo).Substring(sps[0].Length - 8, 8);
                TxtAccYr.Text = sps[1];
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_PurIndentHd", "Indent_No", CashExpenseNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                TxtCashExpDate.Text = Convert.ToDateTime(SW.SWGet_Name("CashExpDate", "Tbl_cashExpenseHD", "CashExpNo", CashExpenseNo)).ToString("dd/MM/yyyy");
                CMonth.Text = SW.SWGet_Name("CMonth", "Tbl_cashExpenseHD", "CashExpNo", CashExpenseNo);
                CmbCashExpType.Text = SW.SWGet_Name("CETYPE", "Tbl_cashExpenseHD", "CashExpNo", CashExpenseNo);
                TxtDepartCode.Text = SW.SWGet_Name("Department", "Tbl_cashExpenseHD", "CashExpNo", CashExpenseNo);
                TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                DisplayHeaderTable(CashExpenseNo);
                DisplayDtTable(CashExpenseNo);
            }
            else
            {

                SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(GridService);
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

            }
        }
        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
        }
        private void CodeGen()
        {
            if (BtnSubmit.Text == "&Submit")
            {
                if (TxtLocationCode.Text != "")
                {
                    TxtCashExpDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    if (SW.SWValidateDate(Convert.ToDateTime(TxtCashExpDate.Text).ToString("MM/dd/yyyy")) == false)
                    {
                        TxtCashExpDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                    }
                    _intIncNo = SW.SWGetMaxCode("Tbl_CashExpenseHd", "Inc_No", "LocationCode", "Accyear", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                    TxtcashexpNo.Text ="CAS"+ Convert.ToString(String.Format("{0:D5}", _intIncNo));
                    TxtAccYr.Text = MdlAuto.StrAccYear;
                }
            }
            TxtInspBy.Text = MdlAuto.StrLoginEmployeeName;
        }
        private void check()
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {

              
                if (Convert.ToString(GridService[i + 1, 10]) == "")
                {
                    GridService[i + 1, 10] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 11]) == "")
                {
                    GridService[i + 1, 11] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 12]) == "")
                {
                    GridService[i + 1, 12] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 13]) == "")
                {
                    GridService[i + 1, 13] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 14]) == "")
                {
                    GridService[i + 1, 14] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 15]) == "")
                {
                    GridService[i + 1, 15] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 16]) == "")
                {
                    GridService[i + 1, 16] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 17]) == "")
                {
                    GridService[i + 1, 17] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 18]) == "")
                {
                    GridService[i + 1, 18] = "0.00";
                }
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
       
   
        public void Callsearch(string _strOpt)
        {
      
                switch (_strOpt)
                {
                   
                       case "InspBy":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOINSPBY", "InspBy", "", "", "", "", "", "", "", "", "");
                        break;
                       case "Location":
                        SW.SWComSearch("PurchaseCallSearch", "SERVICEPOLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                        break;
                       case "BudgetCodeC":
                        //String Month = Convert.ToDateTime(CMonth.Text).ToString("MMM");
                        SW.SWComSearch("PurchaseCallSearch", "BudgetCodeC", "BudgetCodeC", TxtDepartCode.Text, CMonth.Text, "", "", "", "", "", "", "");
                        break;
                       case "Department":
                        SW.SWComSearch("PurchaseCallSearch", "CashDept", "Department", MdlAuto.StrLoginEmployeeCode, "", "", "", "", "", "", "", "");
                        break;
                       case "CashExpenseNo":
                        SW.SWComSearch("PurchaseCallSearch", "CashExpenseNo", "CashExpenseNo", MdlAuto.StrAccYear, "", TxtSCashENo.Text, "","", "", "", "", "");
                        break;
                       case "Supplier":
                        SW.SWComSearch("PurchaseCallSearch", "CashSupplier", "Supplier", "", "", "", "", "", "", "", "", "");
                        break;

 
                }
         
        }

        private void FrmPurSupplier_Load(object sender, EventArgs e)
        {


            if (!String.IsNullOrEmpty(TxtcashexpNo.Text))
            {
                SW.SetFunctionalrights("Purchase", "Cash Expenses");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWRowHeaderNocomp(GridService);
                SW.SWRowHeaderNocomp(GridServicePO);
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtCashExpDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtCashExpDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtCashExpDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                }

            }
            else
            {
                SW.SetFunctionalrights("Purchase", "Cash Expenses");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWFormColor(this);
                SW.SWLabelColor(this);
                SW.SWRowHeaderNocomp(GridService);
                SW.SWRowHeaderNocomp(GridServicePO);

                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                TxtCashExpDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                if (SW.SWValidateDate(Convert.ToDateTime(TxtCashExpDate.Text).ToString("MM/dd/yyyy")) == false)
                {
                    TxtCashExpDate.Text = "01/03/" + SW.AccountYear().Substring(5, 4);
                }

                CodeGen();
                FillGrid();

            }


        }

        private void TxtboxClear()
        {
            TxtLocationCode.Clear();
            TxtLocationName.Clear();
            TxtcashexpNo.Clear();
            TxtAccYr.Clear();
            TxtCessPer.Clear();
            TxtCessAmt.Clear();
            txtEdAmount.Clear();
            txtEdPer.Clear();
            TxtNetAmtHD.Clear();
            TxtShCessAmt.Clear();
            TxtShCessPer.Clear();
            TxtSTAmt.Clear();
            TxtSTPer.Clear();
        }
       
        private void SubTotal()
        {
            //GrdPOSupplier.Rows.Count = 1;
            check();
            Editing();
            double _Qty, _Rate, _Amount, TotalAmt, _accessibleAmt, _Per, _accessibleRate,  AccessTotalAmt, _DisPer, __DisAmount, __TotDisAmount, 
                GST, GST1, _Tax, _TotTax, CGST, SGST, IGST;
            _Amount = 0; TotalAmt = 0; GST = 0.00; GST1 = 0.00; _Tax = 0.00;  _TotTax = 0.00; CGST = 0.00; SGST = 0.00; IGST = 0.00;
            Double GST3 = 0; Double _TotTaxAmt = 0; Double NetAmtV = 0;
            int selectedRow = GridService.Row;
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                _Amount = Convert.ToDouble(GridService[i + 1, 10]);
                 TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
                GST = Convert.ToDouble(GridService[i + 1, 11]);
                GST1 = Convert.ToDouble(GridService[i + 1, 13]);
                GST3 = Convert.ToDouble(GridService[i + 1, 15]);
                GridService[i + 1, 11] = GST;
                GridService[i + 1, 13] = GST1;
                GridService[i + 1, 15] = GST3;

                GridService[i + 1, 12] = ((_Amount) * GST) / 100;
                GridService[i + 1, 14] = ((_Amount) * GST1) / 100;
                GridService[i + 1, 16] = ((_Amount) * GST3) / 100;
               
                CGST = CGST + ((_Amount) * GST) / 100;
                SGST = SGST + ((_Amount) * GST) / 100;
                IGST = IGST + ((_Amount) * GST3) / 100;

                _Tax = Convert.ToDouble(GridService[i + 1, 12]) + Convert.ToDouble(GridService[i + 1, 14]) + Convert.ToDouble(GridService[i + 1, 16]);
                    
                _TotTax = _TotTax + _Tax;
                _TotTaxAmt = _Amount + _Tax;
                NetAmtV = NetAmtV + _TotTaxAmt;
             
                GridService[i + 1, 17] = Convert.ToString(_TotTax);
                GridService[i + 1, 18] = Convert.ToString(_TotTaxAmt);
              
            }
            TxtNetAmtHD.Text = NetAmtV.ToString("0.00");
     
            
           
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
            string com = TxtLocationCode.Text + TxtcashexpNo.Text +"/" + TxtAccYr.Text;

            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("budgetCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("budgetName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BudgetAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("Billdate", typeof(string)));
            DtData.Columns.Add(new DataColumn("SupplierName", typeof(string)));
            DtData.Columns.Add(new DataColumn("GoodDescription", typeof(string)));
            DtData.Columns.Add(new DataColumn("Type", typeof(string)));
            DtData.Columns.Add(new DataColumn("BasicAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("CGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGST", typeof(string)));
            DtData.Columns.Add(new DataColumn("TaxAmount", typeof(Double)));
            DtData.Columns.Add(new DataColumn("FinalAmt", typeof(Double)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("SGSTAmount", typeof(string)));
            DtData.Columns.Add(new DataColumn("IGSTAmount", typeof(string)));

            for (int i = 1; i < GridService.Rows.Count ; i++)
            {
                if (Convert.ToString(GridService[i, 1]) != "")
                {
                    DRow = DtData.NewRow();
                    DRow["budgetCode"] = Convert.ToString(GridService[i, 1]);
                    DRow["budgetName"] = Convert.ToString(GridService[i, 2]);
                    DRow["BudgetAmount"] = Convert.ToDouble(GridService[i, 3]);
                    DRow["BillNo"] = Convert.ToString(GridService[i, 4]);
                    DRow["Billdate"] = Convert.ToString(GridService[i, 5]);
                    DRow["SupplierName"] = Convert.ToString(GridService[i, 7]);
                    DRow["GoodDescription"] = Convert.ToString(GridService[i, 8]);
                    DRow["Type"] = Convert.ToString(GridService[i, 9]);
                    DRow["BasicAmt"] = Convert.ToDouble(GridService[i, 10]);
                    DRow["CGST"] = Convert.ToString(GridService[i, 11]);
                    DRow["CGSTAmount"] = Convert.ToString(GridService[i, 12]);
                    DRow["SGST"] = Convert.ToString(GridService[i, 13]);
                    DRow["SGSTAmount"] = Convert.ToString(GridService[i, 14]);
                    DRow["IGST"] = Convert.ToString(GridService[i, 15]);
                    DRow["IGSTAmount"] = Convert.ToString(GridService[i, 16]);
                    DRow["TaxAmount"] = Convert.ToDouble(GridService[i, 17]);
                    DRow["FinalAmt"] = Convert.ToDouble(GridService[i, 18]);
                    DRow["SINO"] = Convert.ToInt32(i);
                    DtData.Rows.Add(DRow);
                    DtAllocate = DtData;
                }
            }
          
            DtInsert = BL.CashExpenses(com.ToString(), TxtAccYr.Text, TxtCashExpDate.Text, TxtNetAmtHD.Text, 
            TxtcashexpNo.Text.Substring(4), SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")), FlagType, DtAllocate,  TxtInspBy.Text,
            TxtLocationCode.Text,TxtDepartCode.Text,CmbCashExpType.Text,CmbType.Text,CMonth.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                
                MessageBox.Show("Cash Expenses" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (MessageBox.Show("Do you want Print the Datails?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {

                    FrmRptView frmrep1 = new FrmRptView("Reports//LEAVREQ.rpt", ("({Tbl_CashExpenseHd.CashExpNo} = '") + com + "')", "Bt", "", "", 0, "");
                    frmrep1.Show();
                }


                GridService.Rows.Count = 1;
                DtData1.Rows.Clear();
              
                TxtboxClear();
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Cash Expenses");
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");               
                TxtLocationCode.Focus();
                FillGrid();
                CodeGen();
                GridService.Rows.Count = 2;
                CmbCashExpType.SelectedIndex = -1;
                CmbType.SelectedIndex = -1;
                CMonth.SelectedIndex = -1;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {

                switch (SWOT_MFG.MdlAuto.Tmpfield)
                {
                    case "Location":
                        TxtLocationCode.Text = FrmViewNew.listvar;
                        TxtLocationName.Text = FrmViewNew.ListSubVar;
                        TxtCashExpDate.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                        break;

                    case "CashExpenseNo":
                        TxtSCashENo.Text = FrmViewNew.listvar;
                        break;
                    case "Department":
                        TxtDepartCode.Text = FrmViewNew.listvar;
                        TxtDepartName.Text = FrmViewNew.ListSubVar;
                        break;

                    case "Supplier":
                      
                            int RowCount1 = GridService.Rows.Count;
                            if ((GridService.Row + 1) == RowCount1)
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 1))
                            {
                                RowCount1 = GridService.Rows.Count;

                                GridService[RowCount1 - 1, 7] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This Supplier Code are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        else
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 1))
                            {
                                RowCount1 = GridService.Rows.Count;

                                GridService[RowCount1 - 1, 7] = FrmViewNew.ListSubVar;
                               
                            }
                            else
                            {
                                MessageBox.Show("This Supplier Code are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        break;
                 
                    case "BudgetCodeC":                     

                        int RowCount = GridService.Rows.Count;                      
                        if ((GridService.Row + 1) == RowCount)
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 1))
                            {
                                RowCount = GridService.Rows.Count;                                

                                GridService[RowCount - 1,1] = FrmViewNew.listvar;
                                GridService[RowCount - 1,2]  = FrmViewNew.ListSubVar;
                                GridService[RowCount - 1,3] = FrmViewNew.ListSubVar1;                                  
                            }
                            else
                            {
                                MessageBox.Show("This BudgetCode are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        else
                        {
                            if (SW.SWFlexGridCheckReaptedTwo(GridService, FrmViewNew.listvar, FrmViewNew.ListSubVar, 1, 1))
                            {
                                RowCount = GridService.Rows.Count;

                                GridService[RowCount - 1, 1] = FrmViewNew.listvar;
                                GridService[RowCount - 1, 2] = FrmViewNew.ListSubVar;
                                GridService[RowCount - 1, 3] = FrmViewNew.ListSubVar;
                            }
                            else
                            {
                                MessageBox.Show("This BudgetCode are Already Exist", SW.strCompanyName);
                            }
                            SW.SWRowHeaderNoComp(GridService);
                        }
                        break;
                 
                }
           
        }

        public void DisplayHeaderTable(string PoNo)
        {
            int SelectedRow = GridServicePO.Row;
            GridService.Rows.Count = 1;
            po = Convert.ToString(GridServicePO[SelectedRow, 1]);
           
                DataTable dt = new DataTable();
                dt = BL.CashExpensesSelect("SelectHd", PoNo, "", "", "");
                if (dt.Rows.Count > 0)
                {
                    //TxtcashexpNo.Text = (dt.Rows[0]["CashExpNo"].ToString());
                    //TxtAccYr.Text = dt.Rows[0]["Accyear"].ToString();

                    if (Convert.ToString(dt.Rows[0]["CashExpDate"]) == "")
                    {
                        TxtCashExpDate.Text = "";
                    }
                    else
                    {
                        TxtCashExpDate.Text = (Convert.ToDateTime(dt.Rows[0]["CashExpDate"]).ToString("dd/MM/yyyy"));
                    }
                    TxtLocationCode.Text = dt.Rows[0]["LocationCode"].ToString();

                    TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_location", "LocationCode", TxtLocationCode.Text);
                    TxtInspBy.Text = dt.Rows[0]["InspBy"].ToString();
                    TxtDepartCode.Text = dt.Rows[0]["Department"].ToString();
                    TxtDepartName.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDepartCode.Text);
                    CmbCashExpType.Text = dt.Rows[0]["CETYPE"].ToString();
                    CmbType.Text = dt.Rows[0]["ReenhanceType"].ToString();
                    CMonth.Text = dt.Rows[0]["CMonth"].ToString();
                     

                }
           
        }

        public void DisplayDtTable(string PoNo)
        {
            int SelectedRow = GridServicePO.Row;
            GridService.Rows.Count = 1;
            po = Convert.ToString(GridServicePO[SelectedRow, 1]);


            DataTable dt = BL.CashExpensesSelect("SelectDt", PoNo, "", "", "");
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridService.Rows.Add();
                    GridService[i + 1, 1] = dt.Rows[i]["budgetCode"].ToString();
                    GridService[i + 1, 2] = dt.Rows[i]["budgetName"].ToString();
                    GridService[i + 1, 3] = dt.Rows[i]["BudgetAmount"].ToString();
                    GridService[i + 1, 4] = dt.Rows[i]["BillNo"].ToString();
                    GridService[i + 1, 5] = dt.Rows[i]["Billdate"].ToString();
                    GridService[i + 1, 7] = dt.Rows[i]["SupplierName"].ToString();
                    GridService[i + 1, 8] = dt.Rows[i]["GoodDescription"].ToString();
                    GridService[i + 1, 9] = dt.Rows[i]["Type"].ToString();
                    GridService[i + 1, 10] = dt.Rows[i]["BasicAmt"].ToString();
                    GridService[i + 1, 11] = dt.Rows[i]["CGST"].ToString();
                    GridService[i + 1, 12] = dt.Rows[i]["CGSTAmount"].ToString();
                    GridService[i + 1, 13] = dt.Rows[i]["SGST"].ToString();
                    GridService[i + 1, 14] = dt.Rows[i]["SGSTAmount"].ToString();
                    GridService[i + 1, 15] = dt.Rows[i]["IGST"].ToString();
                    GridService[i + 1, 16] = dt.Rows[i]["IGSTAmount"].ToString();
                    GridService[i + 1, 17] = dt.Rows[i]["TaxAmount"].ToString();
                    GridService[i + 1, 18] = dt.Rows[i]["FinalAmt"].ToString();
                }
                SW.SWRowHeaderNocomp(GridService);
                SubTotal();

            }

        }
             

        private void txtSuppCode_KeyDown(object sender, KeyEventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Sup");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
                }
                e.Handled = true;
           
        }

        private void txtSuppCode_DoubleClick(object sender, EventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
          
        }


        private void txtSuppCode_KeyPress(object sender, KeyPressEventArgs e)
        {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Sup");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
          
        }


        private void TxtPoDate_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }



        private void FrmPOSupplier_KeyPress(object sender, KeyPressEventArgs e)
        {
      
                if (e.KeyChar == 13)
                {
                    SW.SWFormKeyPress(this, e.KeyChar);
                }
                SW.EscapeEvent(this, e);         
        }
        private void TxtValidupto_Leave(object sender, EventArgs e)
        {


                if (TxtValidupto.Text != "")
                {
                    if (TxtValidupto.TextLength < 10)
                    {
                        SW.IsDate(TxtValidupto.Text);
                        TxtValidupto.Clear();
                        TxtValidupto.Focus();
                    }
                    else
                    {
                        if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtCashExpDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                        {
                            TxtValidupto.Text = "";
                            TxtValidupto.Focus();
                        }
                    }
                }
          
        }


        private void DTP4_Validated(object sender, EventArgs e)
        {

                if (TxtValidupto.Text != "")
                {
                    if (SW.EntryDtChk("Valid Upto", Convert.ToDateTime(TxtCashExpDate.Text), Convert.ToDateTime(TxtValidupto.Text), "Purchase Order Date") == false)
                    {
                        TxtValidupto.Text = "";
                        TxtValidupto.Focus();
                    }
                }
         
        }

        private void FrmPOSupplier_FormClosing(object sender, FormClosingEventArgs e)
        {
                e.Cancel = true;
                SW.SetFunctionalrights("Purchase", "Cash Expenses");
               // SW.SWCallSave(this, "EXIT");
                SW.SWFormButtonStatus(this, "Exit");        
        }

        private void TxtInspBy_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("InspBy");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
        }

        
        private void TxtInspBy_KeyDown(object sender, KeyEventArgs e)
        {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
       
        }

        private void TxtInspBy_KeyPress(object sender, KeyPressEventArgs e)
        {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("InspBy");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
         
        }

        private void TxtInspBy_Leave(object sender, EventArgs e)
        {
                label5.Visible = false;           
        }


        private void Editing()
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                    String Chk = Convert.ToString(GridService[i + 1, 1]);
                    if ((Convert.ToDouble(GridService[i + 1, 10]) > 0) || (Convert.ToDouble(GridService[i + 1, 12]) > 0))
                    {
                        GridService.Cols[14].AllowEditing = false;
                      
                    }
                    else if ((Convert.ToDouble(GridService[i + 1, 12]) > 0) )
                    {
                        GridService.Cols[10].AllowEditing = false;
                        GridService.Cols[12].AllowEditing = false;

                    }
                    else
                    {
                        GridService.Cols[10].AllowEditing = true;
                        GridService.Cols[12].AllowEditing = true;
                        GridService.Cols[14].AllowEditing = true;
                      
                    }
                
            }

           
        }
     
        private void BtnSubmit_Click(object sender, EventArgs e)
        {
            
            try
            {
                if (BtnSubmit.Text == "&Submit")
                {
                    CodeGen();
                    StrAction = "Save";
                }
                else
                {
                    StrAction = "Update";
                }
                DataTable DtInsert = new DataTable();
                DataTable DtData = new DataTable();
                DataTable DtAllocate = new DataTable();
                string com = TxtLocationCode.Text + TxtcashexpNo.Text + "/" + TxtAccYr.Text;

                DataRow DRow = null;
                DtData.Columns.Add(new DataColumn("budgetCode", typeof(string)));
                DtData.Columns.Add(new DataColumn("budgetName", typeof(string)));
                DtData.Columns.Add(new DataColumn("BudgetAmount", typeof(Double)));
                DtData.Columns.Add(new DataColumn("BillNo", typeof(string)));
                DtData.Columns.Add(new DataColumn("Billdate", typeof(string)));
                DtData.Columns.Add(new DataColumn("SupplierName", typeof(string)));
                DtData.Columns.Add(new DataColumn("GoodDescription", typeof(string)));
                DtData.Columns.Add(new DataColumn("Type", typeof(string)));
                DtData.Columns.Add(new DataColumn("BasicAmt", typeof(Double)));
                DtData.Columns.Add(new DataColumn("CGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("SGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("IGST", typeof(string)));
                DtData.Columns.Add(new DataColumn("TaxAmount", typeof(Double)));
                DtData.Columns.Add(new DataColumn("FinalAmt", typeof(Double)));
                DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
                DtData.Columns.Add(new DataColumn("CGSTAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("SGSTAmount", typeof(string)));
                DtData.Columns.Add(new DataColumn("IGSTAmount", typeof(string)));

                for (int i = 1; i < GridService.Rows.Count; i++)
                {
                    if (Convert.ToString(GridService[i, 1]) != "")
                    {
                        DRow = DtData.NewRow();
                        DRow["budgetCode"] = Convert.ToString(GridService[i, 1]);
                        DRow["budgetName"] = Convert.ToString(GridService[i, 2]);
                        DRow["BudgetAmount"] = Convert.ToDouble(GridService[i, 3]);
                        DRow["BillNo"] = Convert.ToString(GridService[i, 4]);
                        DRow["Billdate"] = Convert.ToString(GridService[i, 5]);
                        DRow["SupplierName"] = Convert.ToString(GridService[i, 7]);
                        DRow["GoodDescription"] = Convert.ToString(GridService[i, 8]);
                        DRow["Type"] = Convert.ToString(GridService[i, 9]);
                        DRow["BasicAmt"] = Convert.ToDouble(GridService[i, 10]);
                        DRow["CGST"] = Convert.ToString(GridService[i, 11]);
                        DRow["CGSTAmount"] = Convert.ToString(GridService[i, 12]);

                        DRow["SGST"] = Convert.ToString(GridService[i, 13]);
                        DRow["SGSTAmount"] = Convert.ToString(GridService[i, 14]);
                        DRow["IGST"] = Convert.ToString(GridService[i, 15]);
                        DRow["IGSTAmount"] = Convert.ToString(GridService[i, 16]);
                        DRow["TaxAmount"] = Convert.ToDouble(GridService[i, 17]);
                        DRow["FinalAmt"] = Convert.ToDouble(GridService[i, 18]);
                        DRow["SINO"] = Convert.ToInt32(i);
                        DtData.Rows.Add(DRow);
                        DtAllocate = DtData;
                    }
                }
                var Results = from row in DtAllocate.AsEnumerable()
                              group row by new { ExpenseCode = row.Field<string>("budgetCode"), BudgetAmount = row.Field<double>("BudgetAmount") } into grp
                              select new
                              {
                                  ExpenseCode = grp.Key.ExpenseCode,
                                  BudgetAmount = grp.Key.BudgetAmount,
                                  Amount = grp.Sum(r => r.Field<double>("FinalAmt"))
                              };
                DataTable Found = new DataTable();
                Found.Columns.Add("budgetCode");
                Found.Columns.Add("BudgetAmount");
                Found.Columns.Add("FinalAmt");
                if (Results.Any())
                {
                    foreach (var item in Results)
                    {
                        Found.Rows.Add(item.ExpenseCode, item.BudgetAmount, item.Amount);
                    }
                }
                for (int j = 0; j < Found.Rows.Count; j++)
                {
                    if (!string.IsNullOrEmpty(Convert.ToString(Found.Rows[j]["BudgetAmount"])))
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(Found.Rows[j]["FinalAmt"])))
                        {
                            if (Convert.ToDouble(Found.Rows[j]["FinalAmt"]) > Convert.ToDouble(Found.Rows[j]["BudgetAmount"]))
                            {
                                MessageBox.Show("Final should not be greater than budget amount For the budget Code " + Convert.ToString(Found.Rows[j]["budgetCode"]), SW.strCompanyName);
                                return;
                            }
                        }
                    }
                }

                if (SW.ValidateForm(this))
                {
                    if (MessageBox.Show("Do you want to " + StrAction + " the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        ChangeRecord(StrAction);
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
                    SW.SetFunctionalrights("Purchase", "Cash Expenses");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    GridService.Rows.Count = 1;   
                    SW.SWCntrlsClear(this);                  
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    CodeGen();
                  
                    GridService.Rows.Count = 2;
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CmbCashExpType.SelectedIndex = -1;
                    CmbType.SelectedIndex = -1;
                    CMonth.SelectedIndex = -1;
                  
                   
                }
          
        }
        private void FillGrid()
        {
            try
            {
                    DataTable dt = new DataTable();
                    dt = BL.CashExpensesSelect("FillGrid", "", "", "", "");
                    SW.SWRowHeaderNocomp(GridServicePO);
                    GridServicePO.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            GridServicePO.Rows.Add();
                            GridServicePO[i + 1, 1] = dt.Rows[i]["CashExpNo"].ToString();
                            GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["CashExpDate"]).ToString("dd/MM/yyyy");
                            GridServicePO[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();


                        }
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

  

        private void TxtSPoNo_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("CashExpenseNo");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
           
        }

        private void TxtSPoNo_Enter(object sender, EventArgs e)
        {
                if (TxtSCashENo.Text == "Press F1 For Choose")
                {
                    TxtSCashENo.Text = "";
                    TxtSCashENo.ForeColor = Color.Black;
                }          
        }

        private void TxtSPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("CashExpenseNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
         
        }

        private void TxtSPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {

                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("CashExpenseNo");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
         
        }

        private void TxtSPoNo_Leave(object sender, EventArgs e)
        {

                if (TxtSCashENo.Text.Length == 0)
                {
                    TxtSCashENo.Text = "Press F1 For Choose";
                    TxtSCashENo.ForeColor = Color.LightGray;
                }
         
        }
        private void TbCtrlSuppPo_SelectedIndexChanged(object sender, EventArgs e)
        {

                if (TbCtrlSuppPo.SelectedTab.Text == "Edit")
                {
                   
                    if (GridServicePO.Rows.Count > 1)
                    {
                        GridService.Rows.Count = 1;
                        StrAction = "Save";
                        StrAction = "Cancel";
                        SW.SWFormButtonStatus(this, "Cancel");
                        FillGrid();
                        GridService.Rows.Count = 2;
                    }
                    else
                    {
                        FillGrid();
                    }
                 
                }
                else
                {
                    if (StrAction == "Cancel")
                    {
                        GridService.Rows.Count = 1;
                        SW.SWCntrlsClear(this);                       
                        StrAction = "Save";
                        BtnSubmit.Text = "&Submit";
                        GridService.Rows.Count = 2;
                        CodeGen();
                    }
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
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
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }
                }
        }

        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

                if (BtnSubmit.Text == "&Submit")
                {
                    Callsearch("Location");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
           
        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label4.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label4.Visible = false;
               // CodeGen();
            }
        }

        private void FrmPOSupplier_Activated(object sender, EventArgs e)
        {

                String Temp = "";
                //Temp = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Update", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp == "")
                {
                    MdlAuto.StrUpate = "1";
                }
                else
                {
                    MdlAuto.StrUpate = "1";
                }
                String Temp1 = "";
              //  Temp1 = SW.SWGetTblFldExa("Parent", "Tbl_UserMenuDetailsPurchase", "Parent", "SupplierPo", "MenuName", "Delete", "Count", "3", "UserName", MdlAuto.StrUserName, "", "");
                if (Temp1 == "")
                {
                    MdlAuto.StrDelete = "1";
                }
                else
                {
                    MdlAuto.StrDelete = "1";
                }
        }

      
        
        private void txtExciseTaxName_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("ExciseTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);

        }

        private void txtSaleTaxName_DoubleClick(object sender, EventArgs e)
        {
                Callsearch("SalesTax");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
          
        }

        private void txtSaleTaxName_KeyDown(object sender, KeyEventArgs e)
        {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {

                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }            
        }

        private void txtSaleTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("SalesTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }            
        }

        private void txtExciseTaxName_KeyDown(object sender, KeyEventArgs e)
        {
 
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);

                }            
        }

        private void txtExciseTaxName_KeyPress(object sender, KeyPressEventArgs e)
        {
                if (e.KeyChar.ToString() != "\r")
                {
                    MdlAuto.tmpCarryStr = e.KeyChar.ToString();
                    Callsearch("ExciseTax");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }            
        }

        private void txtPoNo_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void txtPoNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

      

        private void TxtDelivery_DoubleClick(object sender, EventArgs e)
        {          
                    Callsearch("ToLocation");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);             
          
        }

       

        private void TxtDelivery_KeyDown(object sender, KeyEventArgs e)
        {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ToLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                    }                
           
        }

        private void TxtDelivery_KeyPress(object sender, KeyPressEventArgs e)
        {
                    if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                    {
                        Callsearch("ToLocation");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                        FrmV.ShowDialog(this);
                        e.Handled = true;
                    }             
          
        }               
      
     

        private void txtSSupplierName_DoubleClick(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                Callsearch("SSupplier");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSSupplierName_KeyDown(object sender, KeyEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SSupplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void txtSSupplierName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Back && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SSupplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
            else
            {
                MessageBox.Show("No Data is Available");
            }
        }

        private void GridService_KeyDown(object sender, KeyEventArgs e)
       {
           
                int selectedRow = GridService.Row;
                int keyCode = (int)Keys.F1;
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    //SW.SWGridLastColRowGen(GridPOSupplier, 0, 13);
                }
                if ((int)e.KeyCode == keyCode)
                {
                    if (GridService.ColSel == 3)
                    {

                        {
                            Callsearch("BudgetCodeC");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                            FrmV.ShowDialog(this);
                        }
                    }
                    
                    else
                    {
                        e.SuppressKeyPress = false;
                    }
                }
                if (GridService.ColSel == 6)
                {
                    if (e.KeyCode != Keys.Escape)
                    {
                       
                        if ((int)e.KeyCode == keyCode)
                        {
                            Callsearch("ExpenseCode");
                            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                            FrmV.ShowDialog(this);
                        }
                        else
                        {
                            e.SuppressKeyPress = false;
                            //  e.Handled = true;
                        }
                    }
                    //  e.Handled = true;
                }
                if (Convert.ToString(GridService[GridService.Row, GridService.ColSel]) != "")
                {
                    if (e.KeyCode == Keys.F2)
                    {
                        SW.C1RowDelete(GridService);
                        SW.SWRowHeaderNoComp(GridService);
                    }
                }
                else
                {

                }

                if (e.KeyCode == Keys.F3)
                {
                    SW.C1RowInsert(GridService);
                    SW.SWRowHeaderNoComp(GridService);
                }
                else if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SW.SWFlexLastColRowGen(GridService, GridService.Cols.Count, 13);
                    SW.SWRowHeaderNoComp(GridService);
                }

        }


       

        private void GridServicePO_Click(object sender, EventArgs e)
        {
            if (GridServicePO.MouseRow > 0)
            {
                int SelectedRow = GridServicePO.Row;
                if (Convert.ToString(GridServicePO[SelectedRow, 1]) != "")
                {
                    if (GridServicePO.ColSel == 4)
                    {
                        SW.SetFunctionalrights("Purchase", "Cash Expenses");
                        StrAction = "Update";
                        BtnSubmit.Text = "&Update";
                        string sp = (Convert.ToString(GridServicePO[SelectedRow, 1]));
                        string[] sps;
                        sps = sp.Split("/".ToCharArray());
                        TxtcashexpNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                        TxtAccYr.Text = sps[1];
                      
                        DisplayHeaderTable(Convert.ToString(GridServicePO[SelectedRow, 1]));
                        DisplayDtTable(Convert.ToString((GridServicePO[SelectedRow, 1])));

                        TbCtrlSuppPo.SelectedTab = GridCashExpenses;
                        TxtLocationCode.Focus();
                    
                        SW.SWFormButtonStatus(this, "Update");
                        GridServicePO.Col = 1;
                    }
                    else if (GridServicePO.ColSel == 5)
                    {

                       
                        SW.SetFunctionalrights("Purchase", "Cash Expenses");
                        //if (MdlAuto.StrDelete == "1")
                        //{
                        //    MessageBox.Show("Delete not allowed", CompanyName);
                        //    return;
                        //}
                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                        {
                            //FrmPOSupplier_Activated("",e);
                            String StrDeleteErrorResult;
                            DataTable DeleteDtData = new DataTable();
                            DeleteDtData = BL.CashExpensesSelect("Delete", Convert.ToString(GridServicePO[SelectedRow, 1]), "","","");
                            GridServicePO.Col = 1;
                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                            if (StrDeleteErrorResult == "547")
                            {
                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                            }
                            else if (StrDeleteErrorResult == "No Error")
                            {
                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                TxtSCashENo.Clear();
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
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
            DataTable dt = BL.CashExpensesSelect("FillGrid1", "", "", "", "");
            int rowCount = dt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
            }

        }

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
            {
                if (TxtPageNo.Text != "" && TxtPageNo.Text != "0")
                {
                    SW.PageNovalidate(TxtPageNo, TotalPage, BtnPrevious, BtnFirst, BtnNext, BtnLast);
                }
            }
        }

        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (GridServicePO.Rows.Count > 1)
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

        private void TxtPageNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            SW.PageNoNumeric(TxtPageNo, e);
        
        }

       

      
        private void FillData(DataTable dt)
        {
            GridServicePO.Rows.Count = 1;
            if (dt.Rows.Count > 0)
            {
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    GridServicePO.Rows.Add();
                    GridServicePO[i + 1, 1] = dt.Rows[i]["ServicePoNo"].ToString();
                    GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["ServicePoDate"]).ToString("dd/MM/yyyy");
                    GridServicePO[i + 1, 3] = dt.Rows[i]["SupCode"].ToString();
                    GridServicePO[i + 1, 4] = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupCode"].ToString()); 
                    GridServicePO[i + 1, 5] = dt.Rows[i]["LocationCode"].ToString();
                    GridServicePO[i + 1, 6] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", dt.Rows[i]["LocationCode"].ToString());
                }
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
           
        }

        private void TxtInspBy_Enter(object sender, EventArgs e)
        {
            label5.Visible = true; 
        }

        private void GridService_DoubleClick(object sender, EventArgs e)
        {
            if (GridService.Rows.Count > 1)
            {
                if (GridService.ColSel == 1)
                {
                    //if (ChkOpenPo.Checked == false)
                    {
                        Callsearch("BudgetCodeC");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                        FrmV.ShowDialog(this);
                    }
                }
                if (GridService.ColSel == 6)
                {
                    Callsearch("Supplier");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);

                }
                
            }
        }

       
     
        private void Stringcheck()
        {
            for (int i = 0; i < GridService.Rows.Count - 1; i++)
            {
                if (Convert.ToString(GridService[i + 1, 5]) == "")
                {
                    GridService[i + 1, 5] = "0.00";
                }

                if (Convert.ToString(GridService[i + 1, 7]) == "")
                {
                    GridService[i + 1, 7] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 8]) == "")
                {
                    GridService[i + 1, 8] = "0.00";
                }
                if (Convert.ToString(GridService[i + 1, 9]) == "")
                {
                    GridService[i + 1, 9] = "0.00";
                }
               
            }
        }



        private void CmbStatus_KeyDown(object sender, KeyEventArgs e)
        {
            e.Handled = true;
        }

        private void CmbStatus_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;
        }

       

        private void GridServicePO_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            
        }

        private void GridServicePO_AfterSort(object sender, C1.Win.C1FlexGrid.SortColEventArgs e)
        {
            SW.SWRowHeaderNocomp(GridServicePO);
            GridServicePO.Select(1, 1);
        }
     

        private void GridService_EnterCell(object sender, EventArgs e)
        {
            SubTotal();
        }

        private void GridService_LeaveCell(object sender, EventArgs e)
        {
            check();
        }

  

        private void TxtBudgetCode_DoubleClick(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Scpobudget");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
            }
        }

        private void TxtBudgetCode_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Scpobudget");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void TxtBudgetCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Scpobudget");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }        
        }

        private void TxtDepartName_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
            FrmV.ShowDialog(this);
        }

        private void TxtDepartName_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                FrmV.ShowDialog(this);
                e.Handled = true;
            } 
        }

        private void TxtDepartName_KeyDown(object sender, KeyEventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Department");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "CashExpenses");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                    e.Handled = true;
                }
            }
            e.Handled = true;
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {
                if (TxtSCashENo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.CashExpensesSelect("TextChanged", TxtSCashENo.Text, "", "", "");
                    SW.SWRowHeaderNocomp(GridServicePO);
                    GridServicePO.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            GridServicePO.Rows.Add();
                            GridServicePO[i + 1, 1] = dt.Rows[i]["CashExpNo"].ToString();
                            GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["CashExpDate"]).ToString("dd/MM/yyyy");
                            GridServicePO[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();


                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }
        private void BtnShowAll_Click(object sender, EventArgs e)
        {
            FillGrid();
        }

        private void GridService_Leave(object sender, EventArgs e)
        {
            SubTotal();
        }

        private void TxtSCashENo_TextChanged(object sender, EventArgs e)
        {
            try
            {
                if (TxtSCashENo.Text != "")
                {
                    DataTable dt = new DataTable();
                    dt = BL.CashExpensesSelect("TextChanged", TxtSCashENo.Text, "", "", "");
                    SW.SWRowHeaderNocomp(GridServicePO);
                    GridServicePO.Rows.Count = 1;
                    if (dt.Rows.Count > 0)
                    {
                        for (int i = 0, y = 1; i < dt.Rows.Count; i++, y++)
                        {
                            GridServicePO.Rows.Add();
                            GridServicePO[i + 1, 1] = dt.Rows[i]["CashExpNo"].ToString();
                            GridServicePO[i + 1, 2] = Convert.ToDateTime(dt.Rows[i]["CashExpDate"]).ToString("dd/MM/yyyy");
                            GridServicePO[i + 1, 3] = dt.Rows[i]["LocationCode"].ToString();
                           

                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void GridService_Click(object sender, EventArgs e)
        {

        }

        private void CmbVendorType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbCashExpType.Text == "Reimbursement" || CmbCashExpType.Text == "Direct")
            {
                CmbType.Visible = true;
            }
            else
            {
                //CmbType.SelectedIndex = -1;
                //CmbType.Visible = false;
            }
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Advance")
            {
               
                GridService.Cols[11].Visible = false;
                GridService.Cols[12].Visible = false;
                GridService.Cols[13].Visible = false;
                GridService.Cols[14].Visible = false;
                GridService.Cols[15].Visible = false;
                GridService.Cols[16].Visible = false;
                GridService.Cols[17].Visible = false;

            }
            else
            {
                GridService.Cols[10].Visible = true;
                GridService.Cols[11].Visible = true;
                GridService.Cols[12].Visible = true;
                GridService.Cols[13].Visible = true;
                GridService.Cols[14].Visible = true;
                GridService.Cols[15].Visible = true;
                GridService.Cols[16].Visible = true;
                GridService.Cols[17].Visible = true;
            }
        }
            
    }
}