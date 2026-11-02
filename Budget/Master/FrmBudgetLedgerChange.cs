using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.Data.OleDb;
using C1.Win.C1FlexGrid;
using System.IO;


namespace SWOT_MFG
{
    public partial class FrmBudgetLedgerChange : Form
    {
        SWOTCommon SW = new SWOTCommon();
        Blayer BL = new Blayer();
        //String AggregateEnum, ErrorResult;
        //int _intIncNo;
        //SqlConnection Con;
        System.Data.DataTable dt = new System.Data.DataTable();
        System.Data.DataTable dt1 = new System.Data.DataTable();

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

        public FrmBudgetLedgerChange()
        {
            InitializeComponent();
            new FormBorderizer(this.Controls);
        }

        public void Callsearch(String _strOpt)
        {
            try
            {
                switch (_strOpt)
                {
                    case "ProductNo":
                       /// SW.SWComSearch("select distinct ProductNo,ProductName,a.CustomerCode,b.CustomerName from Tbl_ProductDetailsHd as a,Tbl_CustomerHt as b where a.CustomerCode=b.CustomerCode", "ProductNo", "a.ProductNo", "a.ProductName", this, "where", "Product No", "Product Name", "Desc", "a.CustomerCode", "Customer Code", "a.CustomerName", "Customer Name", "", "", "", "", "", "", "", 0, "");
                       //Select a.MachineCode,b.MachineName from tbl_machinehd a,Tbl_MachineMapping b where a.MachineCode=b.MachineCode and Employeecode='' 
                        if (MdlAuto.StrUserName != "SWOT" && MdlAuto.StrUserName != "swot1")
                        {
                            SW.SWComSearch("Select a.MachineCode,b.MachineName from tbl_machinehd a,Tbl_MachineMapping b where a.MachineCode=b.MachineCode and Employeecode='" + MdlAuto.StrLoginEmployeeCode + "' ", "ProductNo", "a.MachineCode", "b.MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        }
                        else
                        {
                             SW.SWComSearch("Select MachineCode,MachineName from tbl_machinehd where 1=1 ", "ProductNo", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");

                        }
                      // SW.SWComSearch("Select MachineCode,MachineName from tbl_machinehd where 1=1 ", "ProductNo", "MachineCode", "MachineName", this, "where", "Machine Code", "Machine Name", "Desc", "", " ", "", " ", "", "", "", "", "", "", "", 0, "");
                        break;

                    case "EntryNo":
                        if (CmbType.Text == "Purchase Indent")
                        {
                            SW.SWComSearch("Select Indent_No,indent_Dt,a.Department_Code,b.DepartmentName From Tbl_PurIndentHd a, Tbl_DepartmentMaster b where a.Department_Code=b.DepartmentCode", "EntryNo", "Indent_No", "indent_Dt", this, "where", "Indent No", "Indent Date", "Desc", "a.Department_Code", "Department Code", "b.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");
                        }
                        else  if (CmbType.Text == "Subcontractor Po")                        
                        {
                            SW.SWComSearch("Select * from (Select a.PONo,a.PODt,a.Department,b.DepartmentName,a.BudgetCode,a.BudgetName,sum(Amount)Amount From tbl_Scpohd a, Tbl_SCPODt c,Tbl_DepartmentMaster b where a.Department=b.DepartmentCode and a.PONo=c.PONo  group by a.PONo,a.PODt,a.Department,b.DepartmentName,a.BudgetCode,a.BudgetName) as a where 1=1 ", "EntryNo", "PONo", "PODt", this, "where", "Po No", "Po Date", "Desc",  "Department", "Department Code", "DepartmentName", "Department Name", "BudgetCode", "Budget Code", "BudgetName", "Budget Name", "Amount", "Amount","", 0, "");

                        }
                        else if (CmbType.Text == "Service Po")     
                        {
                            SW.SWComSearch("Select * from (Select a.ServicePoNo,a.ServicePoDate,a.Department,b.DepartmentName,a.BudgetCode,a.BudgetName,sum(Amount)Amount From Tbl_Servicepohd a, Tbl_ServicePODt c,Tbl_DepartmentMaster b where a.Department=b.DepartmentCode and a.ServicePoNo=c.ServicePoNo group by a.ServicePoNo,a.ServicePoDate,a.Department,b.DepartmentName,a.BudgetCode,a.BudgetName) As a where 1=1 ", "EntryNo", "ServicePoNo", "ServicePoDate", this, "where", "Service PoNo", "Service PoDate", "Desc", "Department", "Department Code", "DepartmentName", "Department Name", "BudgetCode", "Budget Code", "BudgetName", "Budget Name", "Amount", "Amount", "", 0, "");

                        }
                        else if (CmbType.Text == "Cash Expense")     
                        {
                            SW.SWComSearch(" Select CashexpNo,CashExpDate,Department,b.DepartmentName from  Tbl_Cashexpensehd a, Tbl_DepartmentMaster b where a.Department=b.DepartmentCode", "EntryNo", "CashexpNo", "CashExpDate", this, "where", "Machine Code", "Machine Name", "Desc", "Department", "Department Code", "b.DepartmentName", "Department Name", "", "", "", "", "", "", "", 0, "");

                        }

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

                    case "ProductNo":
                        TxtEntryDate.Text = FrmView.listvar;
                        TxtLedgerName.Text = FrmView.ListSubVar;
                        //txtCustomerGroup.Text = FrmView.ListSubVar1;
                        break;

                    case "EntryNo":
                        if (CmbType.Text == "Purchase Indent")
                        {
                            TxtEntryNo.Text = FrmView.listvar;
                            TxtEntryDate.Text = FrmView.ListSubVar;
                            TxtDeptCode.Text = FrmView.ListSubVar1;
                            TxtDeptName.Text = FrmView.ListSubVar2;
                            DisplayPurIndent(FrmView.listvar);
                        }
                        else if (CmbType.Text == "Subcontractor Po")
                        {
                            TxtEntryNo.Text = FrmView.listvar;
                            TxtEntryDate.Text = FrmView.ListSubVar;
                            TxtDeptCode.Text = FrmView.ListSubVar1;
                            TxtDeptName.Text = FrmView.ListSubVar2;
                            TxtLedgerCode.Text = FrmView.ListSubVar3;
                            TxtLedgerName.Text = FrmView.ListSubVar4;
                            TxtLedgerAmt.Text = FrmView.ListSubVar5;
                        }
                        else if (CmbType.Text == "Service Po")
                        {
                            TxtEntryNo.Text = FrmView.listvar;
                            TxtEntryDate.Text = FrmView.ListSubVar;
                            TxtDeptCode.Text = FrmView.ListSubVar1;
                            TxtDeptName.Text = FrmView.ListSubVar2;
                            TxtLedgerCode.Text = FrmView.ListSubVar3;
                            TxtLedgerName.Text = FrmView.ListSubVar4;
                            TxtLedgerAmt.Text = FrmView.ListSubVar5;
                        }
                        else if (CmbType.Text == "Cash Expense")
                        {
                            TxtEntryNo.Text = FrmView.listvar;
                            TxtEntryDate.Text = FrmView.ListSubVar;
                            TxtDeptCode.Text = FrmView.ListSubVar1;
                            TxtDeptName.Text = FrmView.ListSubVar2;                            
                        }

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
        public void DisplayPurIndent(string PurchaseIndentNo)
        {
            DataTable DT = new DataTable();
            DT = BL.PurIndentselectBudget("SelectHd", PurchaseIndentNo, "", "", "", "", "", "", "", "");
            if (DT.Rows.Count > 0)
            {
                FlexGridPurIndNote.Rows.Count = 1;
                FlexGridPurIndNote.Cols.Count = 14;
                FlexGridPurIndNote[0, 0] = "Sl No.";
                FlexGridPurIndNote[0, 1] = "Item Code";
                FlexGridPurIndNote[0, 2] = "Item Name";
                FlexGridPurIndNote[0, 3] = "Quantity";
                FlexGridPurIndNote[0, 5] = "UOM"; 
                FlexGridPurIndNote[0, 6] = "Rate";
                FlexGridPurIndNote[0, 7] = "Amount";
                FlexGridPurIndNote[0, 8] = "Budget Code";
                FlexGridPurIndNote[0, 9] = "Budget Name";
                FlexGridPurIndNote[0, 10] = "Budget Amount";
                FlexGridPurIndNote[0, 11] = "Transfer Budget Code";
                FlexGridPurIndNote[0, 12] = "Transfer Budget Name";
                FlexGridPurIndNote[0, 13] = "Transfer Budget Amount";

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlexGridPurIndNote.Rows.Add();
                    FlexGridPurIndNote[i + 1, 0] = i + 1;
                    FlexGridPurIndNote[i + 1, 1] = dt.Rows[i]["Item_Code"].ToString();
                    FlexGridPurIndNote[i + 1, 2] = SW.SWGet_Name("ItemName", "Tbl_ItemHd", "Itemcode", dt.Rows[i]["Item_Code"].ToString());
                    FlexGridPurIndNote[i + 1, 3] = dt.Rows[i]["Qty"].ToString();
                    FlexGridPurIndNote[i + 1, 5] = dt.Rows[i]["UOM"].ToString(); //SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString());
                    FlexGridPurIndNote[i + 1, 6] = dt.Rows[i]["Rate"].ToString();
                    FlexGridPurIndNote[i + 1, 7] = dt.Rows[i]["Amount"].ToString();
                    FlexGridPurIndNote[i + 1, 8] = dt.Rows[i]["ExpenseCode"].ToString();
                    FlexGridPurIndNote[i + 1, 9] = dt.Rows[i]["ExpenseName"].ToString();
                    FlexGridPurIndNote[i + 1, 10] = dt.Rows[i]["BudgetAmount"].ToString();
                }

            
            }

        }
        public void DisplayCash(string CashExpense)
        {
            DataTable DT = new DataTable();
            DT = BL.PurIndentselectBudget("SelectHd", CashExpense, "", "", "", "", "", "", "", "");
            if (DT.Rows.Count > 0)
            {
                FlexGridPurIndNote.Rows.Count = 1;
                FlexGridPurIndNote.Cols.Count = 10;
                FlexGridPurIndNote[0, 0] = "Sl No.";
                FlexGridPurIndNote[0, 1] = "Budget Code";
                FlexGridPurIndNote[0, 2] = "Budget Name";
                FlexGridPurIndNote[0, 3] = "Budget Amount";
                FlexGridPurIndNote[0, 5] = "Supplier Code";
                FlexGridPurIndNote[0, 6] = "Good Description";
                FlexGridPurIndNote[0, 7] = "Transfer Budget Code";
                FlexGridPurIndNote[0, 8] = "Transfer Budget Name";
                FlexGridPurIndNote[0, 9] = "Transfer Budget Amount";
            

                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    FlexGridPurIndNote.Rows.Add();
                    FlexGridPurIndNote[i + 1, 0] = i + 1;
                    FlexGridPurIndNote[i + 1, 1] = dt.Rows[i]["budgetCode"].ToString();
                    FlexGridPurIndNote[i + 1, 2] = dt.Rows[i]["budgetName"].ToString();
                    FlexGridPurIndNote[i + 1, 3] = dt.Rows[i]["BudgetAmount"].ToString();
                    FlexGridPurIndNote[i + 1, 5] = dt.Rows[i]["SupplierName"].ToString(); //SW.SWGet_Name("PartyName", "Tbl_VendorHd", "PartyCode", dt.Rows[i]["SupplierCode"].ToString());
                    FlexGridPurIndNote[i + 1, 6] = dt.Rows[i]["GoodDescription"].ToString(); 
               
                }


            }

        }
        private void TxtItemCode_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {

                int keyCode = (int)Keys.F1;
                if ((int)e.KeyCode == keyCode)
                {
                    Callsearch("Item");
                    SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
                    FrmV.Show(this);
                }
                else
                {
                    e.SuppressKeyPress = false;
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void BtnProcess_Click(object sender, EventArgs e)
        {

            try
            {

            //    DataSet ds = new DataSet();


            //    GrdPOFlx.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
              
            //    GrdPOFlx.Tree.Style = TreeStyleFlags.CompleteLeaf;
            //    GrdPOFlx.Tree.Column = 0;
            //    GrdPOFlx.AllowMerging = AllowMergingEnum.RestrictCols;
            //    GrdPOFlx.AllowDragging = AllowDraggingEnum.Both;
            //    GrdPOFlx.AllowFreezing = AllowFreezingEnum.Both;
              

            //    GrdPOFlx.Rows.Count = 5;
            //    GrdPOFlx.Rows.Fixed = 5;
            //    GrdPOFlx.Cols.Count = 18;
            //    // allow merging (that's the whole point)

               

            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[0, i] = "Metal Forms Private Limited" ;
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[1, i] = "";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[2, i] = "COST DATA";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[3, i] = "";
            //    for (int i = 0; i < GrdPOFlx.Cols.Count; i++)
            //        GrdPOFlx[4, i] = "ACTUAL";

            //    GrdPOFlx.Rows[0].AllowMerging = true;
            //    GrdPOFlx.Rows[0].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[1].AllowMerging = true;
            //    GrdPOFlx.Rows[1].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[2].AllowMerging = true;
            //    GrdPOFlx.Rows[2].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[3].AllowMerging = true;
            //    GrdPOFlx.Rows[3].StyleNew.TextAlign = TextAlignEnum.CenterCenter;
            //    GrdPOFlx.Rows[4].AllowMerging = true;
            //    GrdPOFlx.Rows[4].StyleNew.TextAlign = TextAlignEnum.CenterCenter;

            //    GrdPOFlx.ExtendLastCol = true;
            //    //////GrdTrial.Cols[0].Width = GrdTrial.Cols.DefaultSize / 4;
            //    GrdPOFlx.Tree.Style = TreeStyleFlags.Simple;
            //    GrdPOFlx.Tree.Column = 0;

            //    DataTable DtHeaderq = new DataTable();
            //    DtHeaderq = BL.BOMReport("Header", txtProductNo.Text, "");

            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[5, 0] = "Product No :";
            //    GrdPOFlx[5, 1] = DtHeaderq.Rows[0]["ProductNo"].ToString();
            //    GrdPOFlx[5, 4] = "Revision No :";
            //    GrdPOFlx[5, 5] = DtHeaderq.Rows[0]["BOMNo"].ToString();
            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[6, 0] = "PRODUCT NAME: ";
            //    GrdPOFlx[6, 1] = DtHeaderq.Rows[0]["ProductName"].ToString();
            //    GrdPOFlx[6, 4] = "Revision Date :";
            //    GrdPOFlx[6, 5] = DtHeaderq.Rows[0]["BOMDate"].ToString();
            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[7, 0] = "CUSTOMER NAME: ";
            //    GrdPOFlx[7, 1] = DtHeaderq.Rows[0]["CustName"].ToString();
            //    GrdPOFlx[7, 4] = "Page No :";
            //    GrdPOFlx[7, 5] = "";// DtHeaderq.Rows[0]["BOMDate"].ToString();

            //    GrdPOFlx.Rows.Add();

            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[9, 0] = "MATERIAL COST :";

            //    GrdPOFlx.Rows.Add();
                


            //    GrdPOFlx.Rows.Add();
            //    GrdPOFlx[11, 0] = "Raw Material :";
              
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());

        
            }

                
        }

        private void FrmMRPReport_Load(object sender, EventArgs e)
        {
            try
            {
                
               
            }
            catch (Exception ex)
            {
                System.Diagnostics.StackTrace st = new System.Diagnostics.StackTrace(true);
                System.Diagnostics.StackFrame sf = st.GetFrame(0);
                MessageBox.Show(ex.Message.ToString());
            }
        }

        private void FrmMRPReport_FormClosing(object sender, FormClosingEventArgs e)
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
                    cmd.Dispose();
                    con.Close();
                    Environment.Exit(0);
                }
                e.Cancel = true;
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

      

        private void txtProductNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
            FrmV.Show(this);
        }

        private void txtProductNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void txtProductNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if ((int)e.KeyChar == (int)Keys.Enter)
            {
                SW.SWFormKeyPress(this, 13);
            }
            else
            {

                Callsearch("ProductNo");
                ////SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "ProductCost");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "FrmMachineWiseProduction");
                FrmV.Show(this);

            }
            {
                e.Handled = true;
            }
        }

        private void btnExport_Click(object sender, EventArgs e)
        {
            

   
        }

        private void CmbType_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (CmbType.Text == "Purchase Indent" || CmbType.Text == "Cash Expense")
            {
                Pnlledger.Visible = false;
                PnlPurIndent.Visible = true;
            }
            else
            {
                Pnlledger.Visible = true;
                PnlPurIndent.Visible = false;
            }
        }

        private void TxtEntryNo_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetLedgerChange");
            FrmV.Show(this);
        }

        private void TxtEntryNo_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetLedgerChange");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void TxtEntryNo_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Approve");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetLedgerChange");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }

        private void FlexGridPurIndNote_DoubleClick(object sender, EventArgs e)
        {
            Callsearch("ProductNo");
            SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetLedgerChange");
            FrmV.Show(this);
        }

        private void FlexGridPurIndNote_KeyDown(object sender, KeyEventArgs e)
        {
            int keyCode = (int)Keys.F1;
            if ((int)e.KeyCode == keyCode)
            {
                Callsearch("ProductNo");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetLedgerChange");
                FrmV.Show(this);
            }
            else
            {
                e.SuppressKeyPress = false;
            }
        }

        private void FlexGridPurIndNote_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar != (int)Keys.Escape && e.KeyChar != (int)Keys.Enter)
            {
                Callsearch("Approve");
                SWOT_MFG.FrmView FrmV = new SWOT_MFG.FrmView(this, "BudgetLedgerChange");
                FrmV.ShowDialog(this);
                e.Handled = true;
            }
        }


    }
}



            
      