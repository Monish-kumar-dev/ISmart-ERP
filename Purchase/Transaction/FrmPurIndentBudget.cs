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
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalDecisions.ReportSource;
using System.Reflection;
using System.Net;
using System.Net.Mail;
using System.Globalization;
using System.IO;
using System.Diagnostics;
using C1.Win.C1FlexGrid;

using System.IO;
using ZXing;


namespace SWOT_MFG
{
    public partial class FrmPurIndentBudget : Form
    {
        SWOTCommonNew SW = new SWOTCommonNew();
        Blayer BL = new Blayer();
        String StrAction, ErrorResult;
        ReportDocument RptOut = new ReportDocument();
        string PreparedByEmail, ApprovedByEmail, RequstedByEmail = "", SupInspNo = "";

        int _intIncNo;
        DataTable PageDt = new DataTable();
        private int CurrentPageIndex = 1;
        private int TotalPage = 0;
        String UplodeFile = "";
        string FileExtension = "";
        String Attachment = "";
        public FrmPurIndentBudget(string IndentNo = "")
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
            TxtLocationCode.Focus();
            txtPrepare.Text = MdlAuto.StrUserName;
            TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
           //filter();
            SW.SWFormColor(this);
            SW.SWLabelColor(this);
            if (!String.IsNullOrEmpty(IndentNo))
            {
                BtnSubmit.Text = "&Update";
                StrAction = "Update";
                string sp = (Convert.ToString(IndentNo));
                string[] sps;
                sps = sp.Split("/".ToCharArray());
                txtPurIndNo.Text = Convert.ToString(IndentNo).Substring(sps[0].Length - 5, 5);
                txtAccyr.Text = sps[1];
                TxtLocationCode.Text = SW.SWGet_Name("LocationCode", "Tbl_PurIndentHd", "Indent_No", IndentNo);
                TxtLocationName.Text = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", TxtLocationCode.Text);
                txtDt.Text = Convert.ToDateTime(SW.SWGet_Name("Indent_Dt", "Tbl_PurIndentHd", "Indent_No", IndentNo)).ToString("dd/MM/yyyy");
                txtEmpNo.Text = SW.SWGet_Name("Employ_Code", "Tbl_PurIndentHd", "Indent_No", IndentNo);
                txtEmpName.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", txtEmpNo.Text);
                TxtDeptCode.Text = SW.SWGet_Name("Department_Code", "Tbl_PurIndentHd", "Indent_No", IndentNo);
                txtDept.Text = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", TxtDeptCode.Text);
                CmbIndentType.Enabled = false;
                DisplayHeaderTable(IndentNo);
                FlexGridPurIndNote.Cols[3].AllowEditing = false;
                FlexGridPurIndNote.Cols[4].Visible = true;
                DisplayDtTable(IndentNo);

                


            }
        }

        public void call()
        {
            StrAction = "Update";
            BtnSubmit.Text = "&Update";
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

          
        private void FrmPurIndent_Load(object sender, EventArgs e)
        {
            if (!String.IsNullOrEmpty(txtPurIndNo.Text))
            {
                SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                //CmbPageSize.SelectedIndex = 0;
                //this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                //Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                LblHelp.Visible = false;
                label1.Visible = false;
                Lbls3.Visible = true;
                label2.Visible = true;
                //TxtPageNo.Text = "1";

                FlexGridPurIndNote.Cols[6].Editor = this.textBox1;
                FlexGridPurIndNote.Cols[8].Editor = this.textBox2;
                FlexGridPurIndNote.Cols[3].Editor = this.textBox3;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                //TxtLocationCode.Clear();
                //TxtLocationName.Clear();
                //txtPurIndNo.Clear();
                //txtAccyr.Clear();
                //txtEmpNo.Clear();
                //txtEmpName.Clear();
                //TxtDeptCode.Clear();
                //txtDept.Clear();
                //txtPrepare.Clear();
                BtnDrawUpload.Visible = false;

               

            }
            else
            {

                SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                CmbPageSize.SelectedIndex = 0;
                this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                LblHelp.Visible = false;
                label1.Visible = false;
                Lbls3.Visible = true;
                label2.Visible = true;
                //TxtPageNo.Text = "1";

                FlexGridPurIndNote.Cols[6].Editor = this.textBox1;
                FlexGridPurIndNote.Cols[8].Editor = this.textBox2;
                FlexGridPurIndNote.Cols[3].Editor = this.textBox3;
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();

            }


        }

        private void CodeGen()
        {
            if (TxtLocationCode.Text != "")
            {
                _intIncNo = SW.SWGetMaxCode("Tbl_PurIndentHd", "Inc_No", "LocationCode", "Accyr", SWOT_MFG.MdlAuto.StrAccYear, TxtLocationCode.Text);
                txtPurIndNo.Text = Convert.ToString(string.Format("{0:D5}", _intIncNo));
                txtAccyr.Text = Convert.ToString(SW.STGenAccYear().ToString());
                txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
            }
        }

        public void Callsearch(string _strOpt)
        {

            switch (_strOpt)
            {
                case "Purchase":

                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTPURCHASE", "Purchase", MdlAuto.StrAccYear, TxtDepCode.Text, TxtFrom.Text, TxtTo.Text, TxtItemCo.Text,TextLocationCode.Text, "", "", "");
                    break;
                case "Employee":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTEMPLOYEE", "Employee", "", "", "", "", "", "", "", "", "");
                    break;
                case "Employ":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTEMPLOY", "Employ", "", "", "", "", "", "", "", "", "");

                    break;
                case "Approve":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTAPPROVE", "Approve", "", "", "", "", "", "", "", "", "");
                    break;

                case "Item":

                    for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                    {
                        String Group = Convert.ToString(FlexGridPurIndNote[i + 1, 1]);
                        SW.SWComSearch("PurchaseCallSearch", "PURINDENTITEMKUSAKA", "Item", "", "", "", "", "", "", "", "", "");
                    }
                    break;

                case "ExpenseCode":
                    String Month = Convert.ToDateTime(txtDt.Text).ToString("MMM");
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTITEMEXPENSECODE", "ExpenseCode", TxtDeptCode.Text, Month, "", "", "", "", "", "", "");
                       break;
                case "Location":
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTLOCATION", "Location",MdlAuto.StrUserName, "", "", "", "", "", "", "", "");
                    break;
                case "Department":

                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTDEPARTMENT", "Department", MdlAuto.StrAccYear, TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtItemCo.Text,TextLocationCode.Text,  "", "", "");

                    break;

                case "CodeN" :
                    SW.SWComSearch("PurchaseCallSearch", "PURINDENTITEMCODE", "CodeN", MdlAuto.StrAccYear, TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtDepCode.Text,TextLocationCode.Text, "", "", "");
                    break;

                case "LocationN" :
                    SW.SWComSearch("PurchaseCallSearch", "INDENTLOCATION", "LocationN", MdlAuto.StrAccYear, TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtDepCode.Text, TxtItemCo.Text, "", "", "");
                    break;

                case "SupplierCode":
                    SW.SWComSearch("PurchaseCallSearch", "SUPPLIERCODE", "SupplierCode", "", "", "", "", "", "", "", "", "");
                    break;

            }

        }

        public void ShowRecords(SWOT_MFG.FrmViewNew Frm)
        {
            switch (SWOT_MFG.MdlAuto.Tmpfield)
            {
                case "Purchase":
                    TxtSPurIndNo.Text = FrmViewNew.listvar;
                    TxtSPurIndNo.ForeColor = Color.Black;
                    break;

                case "Employee":
                    txtEmpNo.Text = FrmViewNew.listvar;
                    txtEmpName.Text = FrmViewNew.ListSubVar;
                    TxtDeptCode.Text = FrmViewNew.ListSubVar1;
                    txtDept.Text = FrmViewNew.ListSubVar2;
                    FlexGridPurIndNote.Focus();
                    break;

                case "Employ":
                    TxtPrePareCode.Text = FrmViewNew.listvar;
                    txtPrepare.Text = FrmViewNew.ListSubVar;
                    FlexGridPurIndNote.Focus();
                    break;

                case "Approve":
                    TxtApprovedCode.Text = FrmViewNew.listvar;
                    txtApprove.Text = FrmViewNew.ListSubVar;
                    break;



                case "Item":

                    int CurRow = FlexGridPurIndNote.RowSel;
                    if (SW.SWFlexGridCheckReapted(FlexGridPurIndNote, FrmViewNew.listvar, 1))
                    {
                        FlexGridPurIndNote[CurRow, 1] = FrmViewNew.listvar;
                        FlexGridPurIndNote[CurRow, 2] = FrmViewNew.ListSubVar;
                        FlexGridPurIndNote[CurRow, 3] = FrmViewNew.ListSubVar3;
                        FlexGridPurIndNote[CurRow, 6] = FrmViewNew.ListSubVar1;

                    }
                    else
                    {
                        MessageBox.Show("This Item Code Already Exist", SW.strCompanyName);
                    }
                    SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                    FlexGridPurIndNote.Col = 5;
                    break;

                    case "ExpenseCode":
                            
                            int CurRow1 = FlexGridPurIndNote.RowSel;
                            FlexGridPurIndNote[CurRow1, 11] = FrmViewNew.listvar;
                            FlexGridPurIndNote[CurRow1, 12] = FrmViewNew.ListSubVar;
                            FlexGridPurIndNote[CurRow1, 13] = FrmViewNew.ListSubVar1;
                            break;

                case "Location":
                    TxtLocationCode.Text = FrmViewNew.listvar;
                    TxtLocationName.Text = FrmViewNew.ListSubVar;
                    txtDt.Text = SW.SWDateNow().ToString("dd/MM/yyyy");
                    txtEmpNo.Focus();
                    break;

                case "Department":
                    TxtDepCode.Text = FrmViewNew.listvar;
                    TxtDepart.Text = FrmViewNew.ListSubVar;
                    TxtDepart.ForeColor = Color.Black;
                    break;

                case "CodeN":
                    TxtItemCo.Text = FrmViewNew.listvar;
                    TxtItmName.Text = FrmViewNew.ListSubVar;
                    break;

                case "LocationN" :
                    TextLocationCode.Text = FrmViewNew.listvar;
                    TxtLocName.Text = FrmViewNew.ListSubVar;
                    break;

                case "SupplierCode":
                    TxtSupplierCode.Text = FrmViewNew.listvar;
                    TxtSupName.Text = FrmViewNew.ListSubVar;
                    BtnDrawUpload.Enabled = true;
                    break;
            }

        }

        public void DisplayDtTable(string PurchaseIndentNo)
        {

            DataTable DT = new DataTable();
            FlexGridPurIndNote.Rows.Count = 1;
            DT = BL.PurIndentselectBudget("SelectDt", PurchaseIndentNo, "", "", "", "", "", "", "", "");
            for (int i = 0; i < DT.Rows.Count; i++)
            {
                FlexGridPurIndNote.Rows.Add();
                FlexGridPurIndNote[i + 1, 1] = DT.Rows[i]["ItemCode"].ToString();
                FlexGridPurIndNote[i + 1, 2] = DT.Rows[i]["ItemName"].ToString();
                FlexGridPurIndNote[i + 1, 3] = DT.Rows[i]["Qty"].ToString();
                if ((DT.Rows[i]["ReceivedQty"].ToString() == "") || (DT.Rows[i]["ReceivedQty"].ToString() == "NULL"))
                {
                    FlexGridPurIndNote[i + 1, 4] = "0.00";
                }
                else
                {
                    FlexGridPurIndNote[i + 1, 4] = DT.Rows[i]["ReceivedQty"].ToString();
                }
                FlexGridPurIndNote[i + 1, 6] = DT.Rows[i]["UOM"].ToString();
                FlexGridPurIndNote[i + 1, 7] = DT.Rows[i]["Purpose"].ToString();
                FlexGridPurIndNote[i + 1, 8] = DT.Rows[i]["Rate"].ToString();
                FlexGridPurIndNote[i + 1, 9] = DT.Rows[i]["Amount"].ToString();
                FlexGridPurIndNote[i + 1, 11] = DT.Rows[i]["ExpenseCode"].ToString();
                FlexGridPurIndNote[i + 1, 12] = DT.Rows[i]["ExpenseName"].ToString();
                FlexGridPurIndNote[i + 1, 13] = DT.Rows[i]["BudgetAmount"].ToString();
                FlexGridPurIndNote[i + 1, 14] = DT.Rows[i]["Remarks"].ToString();
                string date = DT.Rows[i]["RequiredOn"].ToString();
                if ((DT.Rows[i]["RequiredOn"].ToString() == "") || (DT.Rows[i]["RequiredOn"].ToString() == "NULL"))
                {

                }
                else
                {
                    FlexGridPurIndNote[i + 1, 10] = Convert.ToDateTime(DT.Rows[i]["RequiredOn"]).ToString("dd/MM/yyyy");
                }

                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                Subtotal();
            }


        }

        public void DisplayHeaderTable(string PurchaseIndentNo)
        {

            DataTable DT = new DataTable();
            DT = BL.PurIndentselectBudget("SelectHd", PurchaseIndentNo, "", "", "", "", "", "", "", "");
            if (DT.Rows.Count > 0)
            {
                TxtApprovedCode.Text = DT.Rows[0]["Approved_By"].ToString();
                txtApprove.Text = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", TxtApprovedCode.Text);
                CmbIndentType.Text = DT.Rows[0]["IndentType"].ToString();
                TxtSupplierCode.Text = DT.Rows[0]["SupplierCode"].ToString();
                if (TxtSupplierCode.Text != "")
                {
                    BtnDrawUpload.Enabled = true;
                }
                TxtSupName.Text = SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", DT.Rows[0]["SupplierCode"].ToString());
                if (DT.Rows[0]["CertNo1"].ToString() == "")
                {
                    TxtCert1.Text = "";
                }
                else
                {
                    TxtCert1.Text = DT.Rows[0]["CertNo1"].ToString();
                }
                if (DT.Rows[0]["CertNo2"].ToString() == "")
                {
                    TxtCert2.Text = "";
                }
                else
                {
                    TxtCert2.Text = DT.Rows[0]["CertNo2"].ToString();
                }
                if (DT.Rows[0]["CertNo3"].ToString() == "")
                {
                    TxtCert3.Text = "";
                }
                else
                {
                    TxtCert3.Text = DT.Rows[0]["CertNo3"].ToString();
                }
                TxtAmount.Text = DT.Rows[0]["Amount"].ToString();
            }

        }

        private void Subtotal()
        {

            double _Amount, TotalAmt = 0;
            int selectedRow = FlexGridPurIndNote.Row;
            for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            {
                _Amount = Convert.ToDouble(FlexGridPurIndNote[i + 1, 9]);
                 TotalAmt = TotalAmt + Convert.ToDouble(_Amount);
            }
            TxtAmount.Text = (TotalAmt.ToString());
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

        private void InsertTable(string FlagType)
        {
            if (StrAction == "Save")
            {
                CodeGen();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PurchaseIndentNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SubGroup_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Item_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Required_On", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("ExpenseCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExpenseName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BudgetAmount", typeof(double)));
         
            for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PurchaseIndentNo"] = Convert.ToString(com);
                DRow["SubGroup_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 14]);//9
                DRow["Item_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 1]);
                DRow["Qty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 3]);
                DRow["ReceivedQty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 4]);
                DRow["UOM"] = Convert.ToString(FlexGridPurIndNote[i + 1, 6]);
                DRow["Purpose"] = Convert.ToString(FlexGridPurIndNote[i + 1, 7]);
                DRow["Remarks"] = Convert.ToString(FlexGridPurIndNote[i + 1, 14]);
                DRow["Required_On"] = Convert.ToString(FlexGridPurIndNote[i + 1, 10]);
                DRow["Rate"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 8]);
                DRow["Amount"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 9]);
                DRow["ExpenseCode"] = Convert.ToString(FlexGridPurIndNote[i + 1, 11]);
                DRow["ExpenseName"] = Convert.ToString(FlexGridPurIndNote[i + 1, 12]);
                DRow["BudgetAmount"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 13]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }

            DtInsert = BL.PurIndentHdBudget(com, txtAccyr.Text, txtDt.Text, txtPurIndNo.Text, txtEmpNo.Text,
            TxtDeptCode.Text, TxtPrePareCode.Text, TxtApprovedCode.Text, SWOT_MFG.MdlAuto.StrUserName, (Convert.ToDateTime(SW.SWDateNow()).ToString("dd/MM/yyyy")),
            FlagType, DtAllocate, TxtLocationCode.Text,txtApprove.Text,txtPrepare.Text, CmbIndentType.Text,TxtSupplierCode.Text,
            TxtCert1.Text, TxtCert2.Text, TxtCert3.Text, TxtAmount.Text);

            ErrorResult = BL.checkErrorinDatatable(DtInsert);
            if (ErrorResult == "No Error" || ErrorResult == "No Records")
            {

                MessageBox.Show("PurchaseIndent No" + " " + com + " " + "" + DtInsert.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                if (ChkReverseData("", "Tbl_MailProcess ", "TransactionName", "Purchase Indent Note Budget", "", "", ""))
                {
                    if (MessageBox.Show("Do you want to Continue Send Mail?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                    {
                        LoadReport();
                    }
                }

                FlexGridPurIndNote.Rows.Count = 1;
                SW.SWCntrlsClear(this);
                SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                StrAction = "Save";
                SW.SWFormButtonStatus(this, "Save");
                TxtLocationCode.Focus();
                FillGrid();
                //filter();
                txtPrepare.Text = MdlAuto.StrUserName;
                TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
                FlexGridPurIndNote.Rows.Count = 2;
                textreadonly(TxtLocationCode, txtEmpNo, "add");
                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
               // filter();
                
                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                CodeGen();
                CmbIndentType.Enabled = true;
            }
            else
            {
                MessageBox.Show("Error Result :" + ErrorResult.ToString());
            }
        }

        //private void Emt()
        //{
            //if (TxtSPurIndNo.Text == "Press F1 For Choose")
            //{
            //    TxtSPurIndNo.Text = "";
            //}
            //if (TxtDepart.Text == "Press F1 For Choose")
            //{
            //    TxtDepart.Text = "";
            //}
            
       // }

        //private void sShow()
        //{
        //    if (TxtSPurIndNo.Text == "")
        //    {
        //        TxtSPurIndNo.ForeColor = Color.Gray;
        //        TxtSPurIndNo.Text = "Press F1 For Choose";
        //        this.TxtSPurIndNo.Leave += new System.EventHandler(this.TxtSPurIndNo_Leave);
        //        this.TxtSPurIndNo.Enter += new System.EventHandler(this.TxtSPurIndNo_Enter);
        //    }
        //    if (TxtDepart.Text == "")
        //    {
        //        TxtDepart.ForeColor = Color.Gray;
        //        TxtDepart.Text = "Press F1 For Choose";
        //        this.TxtDepart.Leave += new System.EventHandler(this.TxtDepart_Leave);
        //        this.TxtDepart.Enter += new System.EventHandler(this.TxtDepart_Enter);
        //    }
        //}

        private void txtMatCode_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Item");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtEmpNo_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            }

        }

        private void txtEmpNo_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Employee");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }


        }

        private void txtPrepare_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void txtApprove_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Approve");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }



        private void txtApprove_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Approve");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
            FrmV.ShowDialog(this);
        }



        private void DTP1_ValueChanged(object sender, EventArgs e)
        {

            txtDt.Text = Convert.ToDateTime(DTP1.Text).ToString("dd/MM/yyyy");

        }

        private void txtEmpNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("Employee");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }
        }

        private void txtDept_KeyPress(object sender, KeyPressEventArgs e)
        {

            e.Handled = true;

        }

        private void txtEmpName_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;

        }

        private void txtDt_KeyPress(object sender, KeyPressEventArgs e)
        {
            e.Handled = true;


        }



        private void txtApprove_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Approve");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void txtDt_Leave(object sender, EventArgs e)
        {
            if (txtDt.Text.Length < 10)
            {
                SW.IsDate(txtDt.Text);
                txtDt.Clear();
                txtDt.Focus();
            }
        }


        private void txtApprove_Enter(object sender, EventArgs e)
        {
            LblAppF1Help.Visible = true;
        }

        private void txtApprove_Leave(object sender, EventArgs e)
        {
            LblAppF1Help.Visible = false;
        }

        private void txtEmpNo_Enter(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                LblHelp.Visible = true;
            }

        }

        private void txtEmpNo_Leave(object sender, EventArgs e)
        {

            LblHelp.Visible = false;

        }

        private void FrmPurIndent_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar == 13)
            {
                SW.SWFormKeyPress(this, e.KeyChar);
            }
            SW.EscapeEvent(this, e);

        }



        private void FrmPurIndent_FormClosing(object sender, FormClosingEventArgs e)
        {
            e.Cancel = true;
            SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
            SW.SWCallSave(this, "EXIT");
            SW.SWFormButtonStatus(this, "Exit");

        }



        private void BtnSubmit_Click(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                StrAction = "Save";
            }
            else
            {
                StrAction = "Update";
            }
            if (TxtLocationCode.Text == "")
            {
                MessageBox.Show("Location should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtLocationCode.Focus();
            }
            DataTable DtInsert = new DataTable();
            DataTable DtData = new DataTable();
            DataTable DtAllocate = new DataTable();
            string com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
            DataRow DRow = null;
            DtData.Columns.Add(new DataColumn("PurchaseIndentNo", typeof(string)));
            DtData.Columns.Add(new DataColumn("SubGroup_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Item_Code", typeof(string)));
            DtData.Columns.Add(new DataColumn("Qty", typeof(double)));
            DtData.Columns.Add(new DataColumn("ReceivedQty", typeof(double)));
            DtData.Columns.Add(new DataColumn("UOM", typeof(string)));
            DtData.Columns.Add(new DataColumn("Purpose", typeof(string)));
            DtData.Columns.Add(new DataColumn("Remarks", typeof(string)));
            DtData.Columns.Add(new DataColumn("Required_On", typeof(string)));
            DtData.Columns.Add(new DataColumn("SINO", typeof(int)));
            DtData.Columns.Add(new DataColumn("Rate", typeof(double)));
            DtData.Columns.Add(new DataColumn("Amount", typeof(double)));
            DtData.Columns.Add(new DataColumn("ExpenseCode", typeof(string)));
            DtData.Columns.Add(new DataColumn("ExpenseName", typeof(string)));
            DtData.Columns.Add(new DataColumn("BudgetAmount", typeof(double)));

            for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            {
                DRow = DtData.NewRow();
                DRow["PurchaseIndentNo"] = Convert.ToString(com);
                DRow["SubGroup_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 14]);//9
                DRow["Item_Code"] = Convert.ToString(FlexGridPurIndNote[i + 1, 1]);
                DRow["Qty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 3]);
                DRow["ReceivedQty"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 4]);
                DRow["UOM"] = Convert.ToString(FlexGridPurIndNote[i + 1, 6]);
                DRow["Purpose"] = Convert.ToString(FlexGridPurIndNote[i + 1, 7]);
                DRow["Remarks"] = Convert.ToString(FlexGridPurIndNote[i + 1, 14]);
                DRow["Required_On"] = Convert.ToString(FlexGridPurIndNote[i + 1, 10]);
                DRow["Rate"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 8]);
                DRow["Amount"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 9]);
                DRow["ExpenseCode"] = Convert.ToString(FlexGridPurIndNote[i + 1, 11]);
                DRow["ExpenseName"] = Convert.ToString(FlexGridPurIndNote[i + 1, 12]);
                DRow["BudgetAmount"] = Convert.ToDouble(FlexGridPurIndNote[i + 1, 13]);
                DRow["SINO"] = Convert.ToInt32(i + 1);
                DtData.Rows.Add(DRow);
                DtAllocate = DtData;
            }
            var Results = from row in DtAllocate.AsEnumerable()
                          group row by new { ExpenseCode = row.Field<string>("ExpenseCode"), BudgetAmount = row.Field<double>("BudgetAmount") } into grp
                          select new
                          {
                              ExpenseCode = grp.Key.ExpenseCode,
                              BudgetAmount = grp.Key.BudgetAmount,
                              Amount = grp.Sum(r => r.Field<double>("Amount"))
                          };
            DataTable Found = new DataTable();
            Found.Columns.Add("ExpenseCode");
               Found.Columns.Add("BudgetAmount");
               Found.Columns.Add("Amount");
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
                    if (!string.IsNullOrEmpty(Convert.ToString(Found.Rows[j]["Amount"])))
                    {
                        if (Convert.ToDouble(Found.Rows[j]["Amount"]) > Convert.ToDouble(Found.Rows[j]["BudgetAmount"]))
                        {
                            MessageBox.Show("Amount should not be greater than budget amount For the budget Code " + Convert.ToString(Found.Rows[j]["ExpenseCode"]), SW.strCompanyName);
                            return;
                        }
                    }
                }
            }
            if (CmbIndentType.Text == "")
            {
                MessageBox.Show("Indent Type should not be empty", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                CmbIndentType.Focus();
            }
            else
            {
               
                    if (SW.ValidateForm(this))
                    {
                        if ((SW.SWFlxGridValidate(FlexGridPurIndNote)))
                        {
                            if (SW.ChkReverseData("This Purchase IndentNo", "Tbl_PurIndentApprove", "IndentNo", TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text, "", "", "Purchase Indent Approval"))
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

        private void BtnCancel_Click(object sender, EventArgs e)
        {
            try
            {
                StrAction = "Cancel";
                if (SW.SWCallSave(this, StrAction))
                {
                    SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                    StrAction = "Cancel";
                    SW.SWFormButtonStatus(this, StrAction);
                    FlexGridPurIndNote.Rows.Count = 1;
                    SW.SWCntrlsClear(this);
                    BtnSubmit.Text = "&Submit";
                    StrAction = "Save";
                    TxtLocationCode.Focus();
                    txtPrepare.Text = MdlAuto.StrUserName;
                    TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
                    FlexGridPurIndNote.Rows.Count = 2;
                    textreadonly(TxtLocationCode, txtEmpNo, "add");
                    SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                    CodeGen();
                    CmbIndentType.Enabled = true;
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
            TxtDepCode.Clear();
            SFill("Show");
            TxtSPurIndNo.Focus();
            //filter();
            SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
            DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));


        }

        private void FillGrid()
        {
            DataTable Filldt = new DataTable();
            //FlexGrdPurIndNo.Rows.Count = 1;

            //sShow();
            Filldt = BL.PurIndentselectBudget("FillGrid1", "", "", "", "",TxtItemCo.Text,TxtLocationCode.Text , MdlAuto.StrAccYear, CurrentPageIndex.ToString(), CmbPageSize.Text);

            if (Filldt.Rows.Count > 0)
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlexGrdPurIndNo);
            }
            else
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                FlexGrdPurIndNo.Refresh();
            }
            // FlexGrdPurIndNo.Rows.Count = 1;
            /*if (Filldt.Rows.Count > 0)
            {
                for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdPurIndNo.Rows.Add();
                    FlexGrdPurIndNo[i + 1, 0] = Filldt.Rows[i]["RowNumber"].ToString();
                    FlexGrdPurIndNo[i + 1, 1] = Filldt.Rows[i]["PurchaseIndentNo"].ToString();
                    FlexGrdPurIndNo[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    FlexGrdPurIndNo[i + 1, 3] = Filldt.Rows[i]["EmployeeCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Filldt.Rows[i]["EmployeeCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 5] = Filldt.Rows[i]["DepartmentCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 6] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Filldt.Rows[i]["DepartmentCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 9] = Filldt.Rows[i]["Item_Code"].ToString();

                }



            }*/
        }




        private void TxtSPurIndNo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Purchase");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
            FrmV.ShowDialog(this);

        }

        //private void TxtSPurIndNo_Enter(object sender, EventArgs e)
        //{

        //    if (TxtSPurIndNo.Text == "Press F1 For Choose")
        //    {
        //        TxtSPurIndNo.Text = "";
        //        TxtSPurIndNo.ForeColor = Color.Gray;
        //    }

        //}

        private void TxtSPurIndNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Purchase");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtSPurIndNo_KeyPress(object sender, KeyPressEventArgs e)
        {

            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("Purchase");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        //private void TxtSPurIndNo_Leave(object sender, EventArgs e)
        //{
        //    if (TxtSPurIndNo.Text.Length == 0)
        //    {
        //        TxtSPurIndNo.Text = "Press F1 For Choose";
        //        TxtSPurIndNo.ForeColor = Color.Gray;

        //    }

        //}

        //private void filter()
        //{
        //    TxtSPurIndNo.ForeColor = Color.Gray;
        //    TxtSPurIndNo.Text = "Press F1 For Choose";
        //    this.TxtSPurIndNo.Leave += new System.EventHandler(this.TxtSPurIndNo_Leave);
        //    this.TxtSPurIndNo.Enter += new System.EventHandler(this.TxtSPurIndNo_Enter);
        //    TxtDepart.ForeColor = Color.Gray;
        //    TxtDepart.Text = "Press F1 For Choose";
        //    this.TxtDepart.Leave += new System.EventHandler(this.TxtDepart_Leave);
        //    this.TxtDepart.Enter += new System.EventHandler(this.TxtDepart_Enter);
        //}

        private void TblCtrlPurIndNote_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (TblCtrlPurIndNote.SelectedTab.Text == "Edit")
            {

                if (Convert.ToDouble(FlexGrdPurIndNo.Rows.Count) > 1)
                {
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                    txtPrepare.Text = MdlAuto.StrUserName;
                   // filter();
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    FillGrid();
                    TxtPageNo.Text = "1";
                    this.CurrentPageIndex = 1;
                    TxtPageNo.Text = CurrentPageIndex.ToString();
                    FillGrid();
                    TxtSPurIndNo.Clear();
                    TxtDepart.Clear();
                    TxtItemCo.Clear();
                    TxtLocationCode.Clear();
                    TxtLocationName.Clear();
                    txtPurIndNo.Clear();
                    txtAccyr.Clear();
                    txtEmpNo.Clear();
                    txtEmpName.Clear();
                    TxtDeptCode.Clear();
                    txtDept.Clear();
                    txtPrepare.Clear();
                    txtApprove.Clear();
                   // FlexGridPurIndNote.Clear();
                }

                else
                {
                    FillGrid();
                    TxtPageNo.ReadOnly = true;
                    CmbPageSize.SelectedIndex = 0;
                    this.CalculateTotalPages(Convert.ToInt32(CmbPageSize.Text));
                    Page.Text = "Of " + TotalPage.ToString() + " " + "Pages";
                    TxtPageNo.Text = "1";
                    BtnFirst.Visible = false;
                    BtnLast.Visible = false;
                    BtnPrevious.Visible = false;
                    BtnNext.Visible = false;
                    SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                    DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                   // filter();
                    CmbIndentType.Enabled = true;
                }
            }
            else
            {
                
                if (StrAction == "Cancel")
                {
                    int Currentrow = FlexGridPurIndNote.Row;

                    //StrAction = "Save";
                    // BtnSubmit.Text = "&Submit";

                    txtPrepare.Text = MdlAuto.StrUserName;

                    if (BtnSubmit.Text == "&Submit")
                    {
                        textreadonly(TxtLocationCode, txtEmpNo, "add");
                        //filter();

                    }
                }
            }
        }




        private void TxtLocationCode_DoubleClick(object sender, EventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                Callsearch("Location");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }

        }

        private void TxtLocationCode_KeyDown(object sender, KeyEventArgs e)
        {

            if (BtnSubmit.Text == "&Submit")
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Location");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                        FrmV.ShowDialog(this);
                    }
                    else
                    {
                        e.SuppressKeyPress = false;
                        e.Handled = true;
                    }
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
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            }

        }

        private void TxtLocationCode_Enter(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label1.Visible = true;
            }
        }

        private void TxtLocationCode_Leave(object sender, EventArgs e)
        {
            if (BtnSubmit.Text == "&Submit")
            {
                label1.Visible = false;
                // CodeGen();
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
            if (DTP4.Text != "")
            {
                TxtTo.Text = Convert.ToDateTime(DTP4.Text).ToString("dd/MM/yyyy");
            }

        }

        private void FrmPurIndent_Activated(object sender, EventArgs e)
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


        private void TxtLocationCode_TextChanged(object sender, EventArgs e)
        {
            txtPurIndNo.Focus();

        }

        private void txtEmpNo_TextChanged(object sender, EventArgs e)
        {
            FlexGridPurIndNote.Focus();
        }


        private void TxtDepart_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("Department");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
            FrmV.ShowDialog(this);

        }

        private void TxtDepart_Enter(object sender, EventArgs e)
        {

            if (TxtDepart.Text == "Press F1 For Choose")
            {
                TxtDepart.Text = "";
                TxtDepart.ForeColor = Color.Gray;

            }

        }

        private void TxtDepart_Leave(object sender, EventArgs e)
        {

            if (TxtDepart.Text.Length == 0)
            {
                TxtDepart.Text = "Press F1 For Choose";
                TxtDepart.ForeColor = Color.Gray;
            }

        }

        private void TxtDepart_KeyDown(object sender, KeyEventArgs e)
        {

            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }

        }

        private void TxtDepart_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Department");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }

        }

        private void SFill(String Event)
        {
            DataTable Filldt = new DataTable();

            //FlexGrdPurIndNo.Rows.Count = 1;
            if (Event == "Process")
            {
                Filldt = BL.PurIndentselectBudget("FillGrid", TxtSPurIndNo.Text, TxtFrom.Text, TxtTo.Text, TxtDepCode.Text, TxtItemCo.Text, TextLocationCode.Text, MdlAuto.StrAccYear, "", "");
            }
            else
            {
                Filldt = BL.PurIndentselectBudget("Fill", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "");
            }
            if (Filldt.Rows.Count > 0)
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                SW.SWRowHeaderNocomp(FlexGrdPurIndNo);
            }
            if (Filldt.Rows.Count == 0)
            {
                FlexGrdPurIndNo.DataSource = Filldt;
                FlexGrdPurIndNo.Refresh();
            }
                /*for (int i = 0; i < Filldt.Rows.Count; i++)
                {
                    FlexGrdPurIndNo.Rows.Add();
                    FlexGrdPurIndNo[i + 1, 1] = Filldt.Rows[i]["PurchaseIndentNo"].ToString();
                    FlexGrdPurIndNo[i + 1, 2] = Convert.ToDateTime(Filldt.Rows[i]["PurchaseIndentDate"]).ToString("dd/MM/yyyy");
                    FlexGrdPurIndNo[i + 1, 3] = Filldt.Rows[i]["EmployeeCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 4] = SW.SWGet_Name("EmployeeName", "Tbl_EmployeeMaster", "EmployeeCode", Filldt.Rows[i]["EmployeeCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 5] = Filldt.Rows[i]["DepartmentCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 6] = SW.SWGet_Name("DepartmentName", "Tbl_DepartmentMaster", "DepartmentCode", Filldt.Rows[i]["DepartmentCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 7] = Filldt.Rows[i]["LocationCode"].ToString();
                    FlexGrdPurIndNo[i + 1, 8] = SW.SWGet_Name("LocationName", "Tbl_Location", "LocationCode", Filldt.Rows[i]["LocationCode"].ToString());
                    FlexGrdPurIndNo[i + 1, 9] = Filldt.Rows[i]["ItemCode"].ToString();
                    //FlexGrdPurIndNo[i + 1, 10] = Filldt.Rows[i]["ItemName"].ToString();

                }*/
                

            
        }

        private void button1_Click(object sender, EventArgs e)
        {

            //Emt();
            SFill("Process");
            //sShow();
        }

        private void FlexGridPurIndNote_Enter(object sender, EventArgs e)
        {

            //if (FlexGridPurIndNote.ColSel == 1)
            //{
            //    LblGrdF1Help2.Visible = true;
            //}
            //if (FlexGridPurIndNote.ColSel == 3)
            //{
            //    LblGrdF1Help2.Visible = true;
            //}
            //if (FlexGridPurIndNote.ColSel == 7)
            //{
            //    LblGrdF1Help2.Visible = true;
            //}
            //LblF3RowIns.Visible = true;
            if (FlexGridPurIndNote.Rows.Count > 1)
            {
                LblF2DelRow.Visible = true;
                LblGrdF1Help2.Visible = true;
                LblF3RowIns.Visible = true;
            }
            else
            {
                LblF2DelRow.Visible = false;
                LblGrdF1Help2.Visible = false;
                LblF3RowIns.Visible = false;
            }
            if (FlexGridPurIndNote.ColSel == 8)
            {
                for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                {
                    double Qty = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 4]);
                    double Rate = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 8]);
                    double Amount = Qty * Rate;
                    FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9] = Amount;
                }
            }

        }

        private void FlexGridPurIndNote_Leave(object sender, EventArgs e)
        {
            LblF2DelRow.Visible = false;
            LblGrdF1Help2.Visible = false;
            LblF3RowIns.Visible = false;


        }

        private void FlexGridPurIndNote_KeyDown(object sender, KeyEventArgs e)
        {

            int selectedRow = FlexGridPurIndNote.Row;

            if (FlexGridPurIndNote.ColSel == 1)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("Item");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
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

            if (FlexGridPurIndNote.ColSel == 11)
            {
                if (e.KeyCode != Keys.Escape)
                {
                    int keyCode = (int)Keys.F1;
                    if ((int)e.KeyCode == keyCode)
                    {
                        Callsearch("ExpenseCode");
                        SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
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
         if (e.KeyCode == Keys.F2)
            {
                if (FlexGridPurIndNote.Rows.Count > 1)
                {
                    SW.C1RowDelete(FlexGridPurIndNote);
                    SW.SWRowHeaderNocomp(FlexGridPurIndNote);
                }
            }
            if (FlexGridPurIndNote.ColSel == 7)
            {
                if (e.KeyCode == Keys.Delete)
                {
                    int Row = FlexGridPurIndNote.RowSel;
                    int Col = FlexGridPurIndNote.ColSel;

                    FlexGridPurIndNote.Clear(ClearFlags.Content, Row, Col);

                }
            }


            else if (e.KeyCode == Keys.F3)
            {
                SW.C1RowInsert(FlexGridPurIndNote);
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
            }
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                SW.SWFlexLastColRowGen(FlexGridPurIndNote, FlexGridPurIndNote.Cols.Count, 13);
                SW.SWRowHeaderNocomp(FlexGridPurIndNote);
            }






        }


        public void C1RowDelete(C1.Win.C1FlexGrid.C1FlexGrid GV)
        {
            if ((GV.Rows.Count - GV.Rows.Fixed) > 1)
            {
                if (MessageBox.Show("Do you want to Delete the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    GV.Rows.Remove(GV.RowSel);
                }
                else
                {
                    return;
                }
            }
            else if ((GV.Rows.Count - GV.Rows.Fixed) == 1)
            {
                if (MessageBox.Show("Do you want to Clear the Row?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {

                    GV.Rows.Count = GV.Rows.Fixed;
                    GV.Rows.Count = 2;

                }
                else
                {
                    return;
                }
            }
        }
        private void FlexGridPurIndNote_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {

                if (FlexGridPurIndNote.ColSel == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);
                }

            }

        }



        private void FlexGrdPurIndNo_Click(object sender, EventArgs e)
        {
           
        }

        #region Pagination

        private void CalculateTotalPages(int PageSize)
        {


            PageDt = BL.PurIndentselectBudget("Fill", "", "", "", "", "", MdlAuto.StrAccYear, "", "", "");
            int rowCount = PageDt.Rows.Count;
            this.TotalPage = rowCount / PageSize;
            if (rowCount % PageSize > 0) // if remainder is more than  zero 
            {
                this.TotalPage += 1;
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



        private void TxtPageNo_TextChanged(object sender, EventArgs e)
        {
            if (FlexGrdPurIndNo.Rows.Count > 1)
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

        private void BtnGo_Click(object sender, EventArgs e)
        {
            if (FlexGrdPurIndNo.Rows.Count > 1)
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

        private void TxtPageNo_Validated(object sender, EventArgs e)
        {
            if (FlexGrdPurIndNo.Rows.Count > 1)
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

        private void txtPageSize_KeyPress(object sender, KeyPressEventArgs e)
        {
            //  SW.SWNumeric(txtPageSize.Text, e);
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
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
            TxtSPurIndNo.Focus();
            TxtPageNo.Text = "1";
           // filter();
            TxtDepCode.Clear();
        }

        #endregion

        private void FlexGridPurIndNote_DoubleClick(object sender, EventArgs e)
        {
           
                //if (FlexGridPurIndNote.ColSel == 1)
                //{
                //    Callsearch("Item");
                //    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                //    FrmV.ShowDialog(this);

                //}
           
        }

        private void Add_Click(object sender, EventArgs e)
        {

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

        private void Stringcheck()
        {
            for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            {
                if (Convert.ToString(FlexGridPurIndNote[i + 1, 3]) == "")
                {
                    FlexGridPurIndNote[i + 1, 3] = "0.00";
                }
                if (Convert.ToString(FlexGridPurIndNote[i + 1, 4]) == "")
                {
                    FlexGridPurIndNote[i + 1, 4] = "0.00";
                }
            }
        }




        private void FlexGridPurIndNote_AfterEdit(object sender, C1.Win.C1FlexGrid.RowColEventArgs e)
        {
            try
            {
                Stringcheck();
                if (FlexGridPurIndNote.ColSel == 10)
                {
                    for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(txtDt.Text)))
                        {
                            if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[i + 1, 1])))
                            {
                                if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[i + 1, 10])))
                                {
                                    if (SW.EntryDtChk("Required On", Convert.ToDateTime(txtDt.Text), Convert.ToDateTime(FlexGridPurIndNote[i + 1, 10].ToString()), "Purchase indent Date") == false)
                                    {
                                        int Row = FlexGridPurIndNote.RowSel;
                                        int Col = FlexGridPurIndNote.ColSel;

                                        FlexGridPurIndNote.Clear(ClearFlags.Content, Row, Col);

                                        //FlexGridPurIndNote[i + 1, 6] = SW.SWDateNow().ToString("dd/MM/yyyy");
                                    }
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("Enter Purchase indent Date", SW.strCompanyName);
                            int Row = FlexGridPurIndNote.RowSel;
                            int Col = FlexGridPurIndNote.ColSel;

                            FlexGridPurIndNote.Clear(ClearFlags.Content, Row, Col);
                        }
                    }
                }
                if (FlexGridPurIndNote.ColSel == 8)
                {
                    for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                    {
                        double Qty = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 4]);
                        double Rate = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 8]);
                        double Amount = Qty * Rate;
                        FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9] = Amount;
                    }
                    if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9])))
                    {
                        if (!string.IsNullOrEmpty(Convert.ToString(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 13])))
                        {
                            if (Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9]) > Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 13]))
                            {
                                MessageBox.Show("Amount should not be greater than budget amount", SW.strCompanyName);
                                FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9] = "";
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

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_LeaveCell(object sender, EventArgs e)
        {
            if (FlexGridPurIndNote.ColSel == 8)
            {
                for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                {
                    double Qty = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 4]);
                    double Rate = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 8]);
                    double Amount = Qty * Rate;
                    FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9] = Amount;
                }
            }
        }

        private void FlexGrdPurIndNo_MouseClick(object sender, MouseEventArgs e)
        {
            try
            {
                if (FlexGrdPurIndNo.MouseRow > 0)
                {

                    for (int i = 0; i < FlexGrdPurIndNo.Rows.Count - 1; i++)
                    {
                        int Selectedrow = FlexGrdPurIndNo.Row;
                        if (Selectedrow >= 1)
                        {
                            if (Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]) != "")
                            {
                                if (FlexGrdPurIndNo.ColSel == 10)
                                {
                                    SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                                    StrAction = "Update";
                                    BtnSubmit.Text = "&Update";
                                    TxtLocationName.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 8]);

                                    String LocCode = SW.SWGet_Name("LocationCode", "Tbl_Location", "LocationName", TxtLocationName.Text);
                                    TxtLocationCode.Text = LocCode;
                                    string sp = (Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]));
                                    string[] sps;
                                    sps = sp.Split("/".ToCharArray());
                                    txtPurIndNo.Text = sps[0].ToString().Substring(Convert.ToUInt16(TxtLocationCode.Text.ToString().Length));
                                    txtAccyr.Text = sps[1];
                                    txtDt.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 2]);
                                   

                                    txtEmpName.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 4]);
                                    String EmpCode = SW.SWGet_Name("EmployeeCode", "Tbl_EmployeeMaster", "EmployeeName", txtEmpName.Text);
                                    txtEmpNo.Text = EmpCode;
                                    txtDept.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 6]);
                                    String Deptcode = SW.SWGet_Name("DepartmentCode", "Tbl_DepartmentMaster", "DepartmentName", txtDept.Text);
                                    TxtDeptCode.Text = Deptcode;
                                    
                                    //TxtLocationName.Text = Convert.ToString(FlexGrdPurIndNo[Selectedrow, 8]);
                                    CmbIndentType.Enabled = false;
                                    DisplayHeaderTable(Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]));
                                    DisplayDtTable(Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]));
                                    TblCtrlPurIndNote.SelectedTab = Add;
                                    textreadonly(TxtLocationCode, txtEmpNo, "update");
                                    txtEmpNo.Focus();
                                    SW.SWFormButtonStatus(this, "Update");
                                    textreadonly(TxtLocationCode, txtEmpNo, "update");
                                    FlexGrdPurIndNo.Col = 1;
                                }
                                else if (FlexGrdPurIndNo.ColSel == 11)
                                {
                                    SW.SetFunctionalrights("Purchase", "Purchase Indent Note Budget");
                                    if (MdlAuto.StrDelete == "0")
                                    {
                                        MessageBox.Show("Delete not allowed", CompanyName);
                                        return;
                                    }
                                    FlexGrdPurIndNo.Col = 1;
                                    if (SW.ChkReverseData("This Purchase Indent No", "Tbl_PurIndentApprove", "IndentNo", Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]), "", "", "Purchase Indent Approval"))
                                    {

                                        if (MessageBox.Show("Do you want to Delete the details?", SW.strCompanyName, MessageBoxButtons.YesNo) == DialogResult.Yes)
                                        {
                                           
                                            String StrDeleteErrorResult;
                                            DataTable DeleteDtData = new DataTable();
                                            DeleteDtData = BL.PurIndentselectBudget("Delete", Convert.ToString(FlexGrdPurIndNo[Selectedrow, 1]), "", "", "", "", MdlAuto.StrUserName, "", "", "");
                                            StrDeleteErrorResult = BL.checkErrorinDatatableDelete(DeleteDtData);
                                            if (StrDeleteErrorResult == "547")
                                            {
                                                MessageBox.Show("Referance Key Error", SW.strCompanyName);
                                            }
                                            else if (StrDeleteErrorResult == "No Error")
                                            {
                                                MessageBox.Show("" + DeleteDtData.Rows[0][0].ToString() + "", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);
                                                TxtSPurIndNo.Clear();
                                                FillGrid();
                                                FlexGridPurIndNote.Rows.Count = 1;
                                                SW.SWCntrlsClear(this);
                                                StrAction = "Save";
                                                SW.SWFormButtonStatus(this, "Save");
                                                TxtLocationCode.Focus();
                                                FillGrid();
                                                SW.AccyearValidation(TxtFrom, TxtTo, DTP3, DTP4);
                                                DTP3.Value = Convert.ToDateTime("01/04/" + Convert.ToString(SW.AccountYear().ToString().Substring(0, 4)));
                                                //filter();
                                                txtPrepare.Text = MdlAuto.StrUserName;
                                                TxtPrePareCode.Text = MdlAuto.StrLoginEmployeeCode;
                                                FlexGridPurIndNote.Rows.Count = 2;
                                                textreadonly(TxtLocationCode, txtEmpNo, "add");
                                                SW.SWGetUserLocation(MdlAuto.StrUserName, TxtLocationCode, TxtLocationName);
                                                if (FlexGrdPurIndNo.Rows.Count > 1)
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = false;
                                                }
                                                else
                                                {
                                                    TxtPageNo.Text = "1";
                                                    TxtPageNo.ReadOnly = true;

                                                }
                                                FlexGrdPurIndNo.Col = 1;
                                                CmbIndentType.Enabled = true;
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
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void c1TextBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_MouseDoubleClick(object sender, MouseEventArgs e)
        {
            if ((FlexGridPurIndNote.MouseCol > 0) && (FlexGridPurIndNote.MouseRow > 0))
            {

                if (FlexGridPurIndNote.ColSel == 1)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);

                }

                if (FlexGridPurIndNote.ColSel == 11)
                {
                    Callsearch("ExpenseCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);

                }
            }
        }

        private void TxtTo_Validated(object sender, EventArgs e)
        {
            
           
        }

        private void textBox3_KeyPress(object sender, KeyPressEventArgs e)
        {

            SW.FlexAllowNumeric(textBox3, e);
        }

        private void textBox3_Validated(object sender, EventArgs e)
        {
            SW.NumberFormat(textBox3);
        }

        private void FlexGridPurIndNote_SetupEditor(object sender, RowColEventArgs e)
        {
            FlexGridPurIndNote.Cols[6].Editor = this.textBox1;
            FlexGridPurIndNote.Cols[8].Editor = this.textBox2;
            FlexGridPurIndNote.Cols[3].Editor = this.textBox3;
        }

        private void FlexGriPurIndNote_Leave(object sender, EventArgs e)
        {
            if (FlexGridPurIndNote.ColSel == 8)
            {
                for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                {
                    double Qty = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 4]);
                    double Rate = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 8]);
                    double Amount = Qty * Rate;
                    FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 9] = Amount;
                }
            }
        }

        private void FlexGridPurIndNote_CellChecked(object sender, RowColEventArgs e)
        {
            
        }

        private void FlexGridPurIndNote_KeyPressEdit(object sender, KeyPressEditEventArgs e1)
        {

        }

        private void FlexGridPurIndNote_ChangeEdit(object sender, EventArgs e)
        {
          
        }

        private void TxtFrom_Validated(object sender, EventArgs e)
        {

        }

        private void FlexGridPurIndNote_BeforeEdit(object sender, RowColEventArgs e)
        {
             int CurrentRow = FlexGridPurIndNote.Row;
             if (CurrentRow >= 1)
             {
                 for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
                 {
                     if (Convert.ToString(FlexGridPurIndNote[CurrentRow, 1]) == "")
                     {
                         e.Cancel = true;
                     }
                 }
             }
        }

        private void LblIndentType_Click(object sender, EventArgs e)
        {

        }

        private void LblS7_Click(object sender, EventArgs e)
        {

        }

        private void TxtItemCo_DoubleClick(object sender, EventArgs e)
        {

            Callsearch("CodeN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
            FrmV.ShowDialog(this);
        }

        private void TxtItemCo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("CodeN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtItemCo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter && e.KeyChar != (int)Keys.Tab)
            {
                Callsearch("CodeN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            TxtSPurIndNo.Clear();
            TxtDepart.Clear();
            TxtDepCode.Clear();
            TxtItemCo.Clear();
            TxtItmName.Clear();
            TextLocationCode.Clear();
            TxtLocName.Clear();



        }

        private void TextLocationCode_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("LocationN");
            SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
            FrmV.ShowDialog(this);
        }

        private void TextLocationCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("LocationN");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FlexGridPurIndNote_Click(object sender, EventArgs e)
        {

            //if (FlexGridPurIndNote.ColSel == 9)
            //{
            //    for (int i = 0; i < FlexGridPurIndNote.Rows.Count - 1; i++)
            //    {
            //        double Qty = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 4]);
            //        double Rate = Convert.ToDouble(FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 8]);
            //        double Amount = Qty * Rate;
            //        FlexGridPurIndNote[FlexGridPurIndNote.RowSel, 13] = Amount;
            //    }
            //}
        }

        private void TxtSupplierCode_DoubleClick(object sender, EventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
                Callsearch("SupplierCode");
                SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                FrmV.ShowDialog(this);
            //}
        }

        private void TxtSupplierCode_KeyDown(object sender, KeyEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }
            //}
        }

        private void TxtSupplierCode_KeyPress(object sender, KeyPressEventArgs e)
        {
            //if (BtnSubmit.Text == "&Submit")
            //{
                if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
                {
                    Callsearch("SupplierCode");
                    SWOT_MFG.FrmViewNew FrmV = new SWOT_MFG.FrmViewNew(this, "PurchaseBudget");
                    FrmV.ShowDialog(this);
                    e.Handled = true;
                }
            //}
        }

        private void BtnBrowse1_Click(object sender, EventArgs e)
        {
            CodeGen();
            if (Convert.ToString(txtPurIndNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert1.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert1.Text));
                }
            }
        }

        private void BtnBrowse2_Click(object sender, EventArgs e)
        {
            CodeGen();
            if (Convert.ToString(txtPurIndNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert2.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert2.Text));
                }
            }
        }

        private void BtnBrowse3_Click(object sender, EventArgs e)
        {
            CodeGen();
            if (Convert.ToString(txtPurIndNo.Text) != "")
            {
                DialogResult result = openFileDialog1.ShowDialog(); // Show the dialog.
                if (result == DialogResult.OK) // Test result.
                {
                    string file = openFileDialog1.FileName;
                    String filename = DialogResult.ToString();
                    TxtCert3.Text = file;
                    FileExtension = Path.GetExtension(Convert.ToString(TxtCert3.Text));
                }
            }
        }

        private void BtnPreview1_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtPurIndNo.Text) != "")
            {
                if (Convert.ToString(TxtCert1.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtCert1.Text));
                }
            }
        }

        private void BtnPreview2_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtPurIndNo.Text) != "")
            {
                if (Convert.ToString(TxtCert2.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtCert2.Text));
                }
            }
        }

        private void BtnPreview3_Click(object sender, EventArgs e)
        {
            if (Convert.ToString(txtPurIndNo.Text) != "")
            {
                if (Convert.ToString(TxtCert3.Text) != "")
                {
                    System.Diagnostics.Process.Start(Convert.ToString(TxtCert3.Text));
                }
            }
        }

        private void BtnUpload_Click(object sender, EventArgs e)
        {
            if (TxtCert1.Text != "")
            {
                String Path = Convert.ToString(TxtCert1.Text);
                string item = Convert.ToString(TxtLocationCode.Text + txtPurIndNo.Text + '-' + txtAccyr.Text + "-1");
                FileCopy(Path, item);
                TxtCert1.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert2.Text != "")
            {
                String Path = Convert.ToString(TxtCert2.Text);
                string item = Convert.ToString(TxtLocationCode.Text + txtPurIndNo.Text + '-' + txtAccyr.Text + "-2");
                FileCopy(Path, item);
                TxtCert2.Text = Convert.ToString(UplodeFile);
            }
            if (TxtCert3.Text != "")
            {
                String Path = Convert.ToString(TxtCert3.Text);
                string item = Convert.ToString(TxtLocationCode.Text + txtPurIndNo.Text + '-' + txtAccyr.Text + "-3");
                FileCopy(Path, item);
                TxtCert3.Text = Convert.ToString(UplodeFile);
            }
        
            MessageBox.Show("File Uploaded Successfully", SW.strCompanyName);
            //PnlUpload.Visible = false;
        }
        private void FileCopy(string filepath, string Item)
        {
            try
            {
                if (Convert.ToString(filepath) != "")
                {
                    //string com = TxtLocationCode.Text + TxtInspNo.Text + '-' + TxtAccYear.Text;
                    string sp = filepath;
                    string[] sps;
                    sps = sp.Split(".".ToCharArray());
                    string fileName = Item;

                    string sourcePath = filepath;
                    string targetPath = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Purchase Indent Document";

                    string sourceFile = System.IO.Path.Combine(sourcePath);
                    UplodeFile = System.IO.Path.Combine(sourcePath);
                    string destFile = System.IO.Path.Combine(targetPath, fileName + "." + sps.Last());

                    if (!System.IO.Directory.Exists(targetPath))
                    {
                        System.IO.Directory.CreateDirectory(targetPath);
                    }
                    UplodeFile = destFile;

                    string ExsitFile = System.IO.Path.GetDirectoryName(Application.StartupPath).Replace("bin", "") + "\\Attached Documents\\Purchase Indent Document\\" + fileName + "." + sps.Last();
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
        private void BtnUpCancel_Click(object sender, EventArgs e)
        {
            //PnlUpload.Visible = false;
        }

        private void BtnDrawUpload_Click(object sender, EventArgs e)
        {
            //PnlUpload.Visible = true;
            //PnlUpload.BringToFront();
        }

        private void PnlUpload_Paint(object sender, PaintEventArgs e)
        {

        }

        private void FlexGridPurIndNote_EnterCell(object sender, EventArgs e)
        {
            Subtotal();
        }
        private void LoadReport()
        {
            try
            {
                string Title3 = "", SS = "", ServerPort = "", UserName = "", Password = "";
                string FromEmail = "", ToMail = "";
                String com = TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text;
                RptOut = new ReportDocument();
                string PathNew = Path.GetDirectoryName(Application.StartupPath).Replace("bin", "");
                String reportPath = String.Format("{0}" + "Reports\\PurIndentTran.rpt", PathNew);
                RptOut.Load(reportPath);
                ConnectionInfo connectionInfo = new ConnectionInfo();
                connectionInfo.ServerName = SW.ini_SERVERNAME.Trim();
                if (Convert.ToString(MdlAuto.StrAccYearNew) == "" || Convert.ToString(MdlAuto.StrAccYearNew) == "2019-2020" || Convert.ToString(MdlAuto.StrAccYearNew) == "2018-2019")
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                else
                {
                    connectionInfo.DatabaseName = SW.ini_DATABASENAME.Trim();
                }
                connectionInfo.UserID = SW.ini_USERID.Trim();
                connectionInfo.Password = SW.ini_PASSWORD.Trim();



                Tables tables = RptOut.Database.Tables;
                foreach (CrystalDecisions.CrystalReports.Engine.Table table in tables)
                {
                    TableLogOnInfo tableLogonInfo = table.LogOnInfo;
                    tableLogonInfo.ConnectionInfo = connectionInfo;
                    table.ApplyLogOnInfo(tableLogonInfo);
                }
                RptOut.Refresh();
                RptOut.RecordSelectionFormula = ("({Tbl_purIndentHd.Indent_No} = '") + com + "')";
                MailMessage mail = new MailMessage();

                #region AddMailDetails
                DataTable Dtmail = new DataTable();
                DataTable Dt = new DataTable();
                DataTable dt = new DataTable();
                String EmployeeCode = SW.SWGet_Name("EmployeeCode", "Tbl_logindetails", "UserName", SWOT_MFG.MdlAuto.StrUserName);
                dt = BL.POSupplierMail("GetEmailID", TxtLocationCode.Text + txtPurIndNo.Text + "/" + txtAccyr.Text, EmployeeCode);
                if (dt.Rows.Count > 0)
                {
                    FromEmail = dt.Rows[0]["Email1"].ToString();
                }
                else
                {
                    MessageBox.Show("Please Update the UserMail information");
                    return;
                }
                Dt = BL.MailProcesshd("GetEmailID", Dtmail, "", "", "Purchase Indent Note Budget", "", "", "", "");
                if (Dt.Rows.Count > 0)
                {

                    SmtpClient SmtpServer = new SmtpClient("smtp.gmail.com");
                    SmtpClient client = new SmtpClient();
                    DataTable DtPartyMail = new DataTable();
                    //FromEmail = Dt.Rows[0]["FromMail"].ToString();
                    ToMail = Dt.Rows[0]["ToMail"].ToString();
                    string CC = Dt.Rows[0]["CC"].ToString();
                    string BCC = Dt.Rows[0]["BCC"].ToString();
                    ServerPort = Dt.Rows[0]["SmtpServer"].ToString();
                    UserName = Dt.Rows[0]["UserName"].ToString();
                    Password = Dt.Rows[0]["Password"].ToString();
                    mail = new MailMessage(FromEmail, ToMail);
                    mail.IsBodyHtml = true;
                    mail.Subject = "Purchase Indent Note Budget";
                    mail.Attachments.Add(new Attachment(RptOut.ExportToStream(CrystalDecisions.Shared.ExportFormatType.PortableDocFormat), "" + com + ".pdf"));

                    if (CC != "")
                    {
                        mail.CC.Add(CC);
                    }
                    SmtpServer.Port = 587;

                    SmtpServer.EnableSsl = true;
                    client.UseDefaultCredentials = true;
                    SmtpServer.Credentials = new System.Net.NetworkCredential(UserName, Password);
                    SmtpServer.Send(mail);
                    MessageBox.Show("E-Mail Send Successfully...", SW.strCompanyName, MessageBoxButtons.OK, MessageBoxIcon.Information);

                }
                else
                {
                    MessageBox.Show("Please Update the Mail information", SW.strCompanyName);
                    return;
                }

                #endregion
            }
            catch (Exception ex)
            {
                MessageBox.Show("E-Mail not Send. " + ex.Message);
            }

        }
        public static string ConvertDataTableToHTMLNEW(DataTable dt, string Title = "")
        {
            string html = "<table style='border-collapse: collapse;'>";
            int i;
            //
            html += "<tr>";
            html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;text-align:center;' colspan='" + dt.Columns.Count + "'>" + Title + "</th>";
            html += "</tr>";
            //add header row
            html += "<tr>";
            for (i = 0; i < dt.Columns.Count; i++)
                html += "<th style='border: 1px solid #dddddd; text-align: left; padding: 2px;background:yellowgreen;'>" + dt.Columns[i].ColumnName + "</th>";
            html += "</tr>";
            //add rows

            for (i = 0; i < dt.Rows.Count - 1; i++)
            {
                if ((i + 1) % 2 == 0)
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #ffffe6; '>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
                else
                {
                    html += "<tr>";
                    for (int j = 0; j < dt.Columns.Count; j++)
                        html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px; background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
                    html += "</tr>";
                }
            }

            html += "<tr>";
            for (int j = 0; j < dt.Columns.Count; j++)
                html += "<td style='border: 1px solid #dddddd; text-align: left; padding: 2px;background: #f0f0f5;'>" + dt.Rows[i][j].ToString() + "</td>";
            html += "</tr>";

            html += "</table>";
            return html;
        }
        public bool ChkReverseData(String Msg, string strTblName, string strFieldName, string strData, string strFieldName1, string strData1, String Msg1)
        {
            bool _retChk = false;
            string _sql;
            SWOTCommonNew SW = new SWOTCommonNew();
            SqlConnection vmCon = SW.SwotConnection();
            if (strData1 != "" && strData != "")
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' and " + strFieldName1 + "='" + strData1 + "' ";
            }
            else
            {
                _sql = "select count(*) Counts from " + strTblName + " where " + strFieldName + "='" + strData + "' ";
            }
            SqlCommand vmcmd = new SqlCommand(_sql, vmCon);
            vmCon.Open();
            int _Counts = Convert.ToInt32(vmcmd.ExecuteScalar());
            if (_Counts > 0)
            {
                _retChk = true;

            }
            else
            {
                _retChk = false;
            }
            vmCon.Close();
            return _retChk;
        }
    }

}